/* RAPIH1900 - pembuat Excel dari template.xlsx (format sama seperti file acuan). */
(function () {
  var R = window.R;

  // ---------- nama area ----------
  function namaArea(ws) { return ws.name.replace(/[\s.]+$/, ''); }   // 'MOBIL KEPALA.' -> 'MOBIL KEPALA'
  function kunci(s) { return String(s || '').toUpperCase().replace(/\s+/g, ' ').replace(/[\s.]+$/, '').trim(); }

  // Nama pendek untuk di Excel: buang keterangan dalam kurung.
  function pendek(s) {
    var t = String(s || '').replace(/\s*\(.*$/, '').replace(/[\[\]:*?\/\\]/g, ' ').replace(/\s+/g, ' ').trim();
    return t || String(s || '').slice(0, 31);
  }

  // nama sheet unik (maks 31 huruf, tidak boleh kembar)
  function namaUnik(dasar, dipakai) {
    var base = pendek(dasar).slice(0, 31), nama = base, n = 2;
    while (dipakai[nama.toUpperCase()]) {
      var suf = ' ' + n++;
      nama = base.slice(0, 31 - suf.length) + suf;
    }
    dipakai[nama.toUpperCase()] = 1;
    return nama;
  }

  // petugas yang benar-benar mengisi slot itu pada bulan tersebut (urut tanggal); kosong -> pemegang sekarang
  function pemilikBulan(rows, sekarang) {
    var n = [];
    rows.filter(function (x) { return x.oleh; })
      .sort(function (a, b) { return a.tanggal < b.tanggal ? -1 : 1; })
      .forEach(function (x) { if (n.indexOf(x.oleh) < 0) n.push(x.oleh); });
    return n.length ? n : (sekarang ? [sekarang] : []);
  }

  // ---------- util sel gabungan (merge) ----------
  function kolNo(s) { var n = 0; for (var i = 0; i < s.length; i++) n = n * 26 + s.charCodeAt(i) - 64; return n; }
  function parseRange(a) {
    var m = String(a).match(/^\$?([A-Z]+)\$?(\d+):\$?([A-Z]+)\$?(\d+)$/);
    return m ? { left: kolNo(m[1]), top: +m[2], right: kolNo(m[3]), bottom: +m[4] } : null;
  }
  function gabung(ws, r) {
    if (ws.mergeCellsWithoutStyle) ws.mergeCellsWithoutStyle(r.top, r.left, r.bottom, r.right);
    else ws.mergeCells(r.top, r.left, r.bottom, r.right);
  }
  function daftarMerge(ws) {
    return (ws.model.merges || []).map(parseRange).filter(Boolean);
  }
  function lepasSemua(ws) {
    (ws.model.merges || []).slice().forEach(function (m) { ws.unMergeCells(m); });
  }

  // gandakan sheet ruangan sejenis untuk slot/ruangan baru (nama sementara, diganti di akhir)
  var seq = 0;
  function klonSheet(wb, src) {
    var ns = wb.addWorksheet('~klon' + (++seq));
    var m = JSON.parse(JSON.stringify(src.model));
    m.name = ns.name; m.mergeCells = src.model.merges;
    ns.model = m;
    ns._lama = (src._lama || []).slice();
    return ns;
  }

  // ganti teks nama ruangan lama di judul sheet (baris 1-8) dengan nama pendek yang baru
  function perbaruiJudul(ws, namaBaru) {
    var daftar = (ws._lama || []).filter(Boolean);
    for (var r = 1; r <= 8; r++) ws.getRow(r).eachCell(function (c) {
      if (typeof c.value !== 'string') return;
      for (var i = 0; i < daftar.length; i++) {
        var lp = pendek(daftar[i]).replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
        var re = new RegExp(lp + '(\\s*\\([^)]*(\\)|$))?', 'i');
        if (re.test(c.value)) { c.value = c.value.replace(re, namaBaru); break; }
      }
    });
  }

  // kolom label "NAMA / NIK / ..." di kanan atas (TOILET = Z, lainnya = Y)
  function kolLabel(ws, gab) {
    for (var r = 2; r <= 3; r++) {
      for (var c = 20; c <= 32; c++) {
        var v = ws.getCell(r, c).value;
        if (typeof v === 'string' && v.trim().toUpperCase().indexOf('NAMA') === 0) return c;
      }
    }
    // cadangan: kolom tepat setelah kotak judul (gabungan yang mulai di D2)
    var j = (gab || daftarMerge(ws)).filter(function (m) { return m.top === 2 && m.left === 4; })[0];
    return j ? j.right + 1 : 25;
  }

  // ruangan/kategori baru (tidak punya template sendiri): judul & label disesuaikan, bukan "TOILET"
  function judulKategori(ws, kategori) {
    var nama = String(kategori || '').replace(/\s+\d+$/, '').replace(/\s+/g, ' ').trim().toUpperCase();
    if (!nama) return;
    ws.getCell(2, 4).value = 'CHECKLIST KEBERSIHAN ' + nama + '\nPPPK BPS PROVINSI KEPULAUAN BANGKA BELITUNG';
    ws.getCell(4, kolLabel(ws)).value = 'RUANG';          // label sebelum "LANTAI"
  }

  // cari baris pekerjaan (kolom A angka), baris paraf, dan baris akhir
  function pindai(ws) {
    var o = { tugas: [], petugas: 0, pengawas: 0, akhir: 0 };
    for (var r = 9; r <= ws.rowCount; r++) {
      var a = ws.getCell(r, 1).value;
      if (typeof a === 'number') { o.tugas.push(r); o.akhir = r; }
      else if (typeof a === 'string') {
        var s = a.trim().toUpperCase();
        if (s === 'PARAF PETUGAS') o.petugas = r;
        if (s === 'PARAF PENGAWAS') o.pengawas = r;
      }
    }
    return o;
  }

  // tambah baris pekerjaan TANPA merusak sel gabungan (bagian paraf, keterangan, tanda tangan)
  function tambahBaris(ws, src, tambah) {
    var asli = daftarMerge(ws);
    lepasSemua(ws);
    ws.duplicateRow(src, tambah, true);
    asli.forEach(function (r) {
      var b = { left: r.left, right: r.right, top: r.top, bottom: r.bottom };
      if (b.top > src) { b.top += tambah; b.bottom += tambah; }
      else if (b.bottom > src) { b.bottom += tambah; }
      gabung(ws, b);
      if (r.top === src && r.bottom === src) {            // gabungan di baris pekerjaan -> ikut ke baris baru
        for (var i = 1; i <= tambah; i++) gabung(ws, { left: r.left, right: r.right, top: src + i, bottom: src + i });
      }
    });
  }

  // hapus baris pekerjaan berlebih TANPA merusak sel gabungan di bawahnya
  function hapusBaris(ws, mulai, jumlah) {
    if (jumlah <= 0) return;
    var asli = daftarMerge(ws);
    lepasSemua(ws);
    ws.spliceRows(mulai, jumlah);
    asli.forEach(function (r) {
      if (r.top >= mulai && r.bottom < mulai + jumlah) return;
      var b = { left: r.left, right: r.right, top: r.top, bottom: r.bottom };
      if (b.top >= mulai + jumlah) { b.top -= jumlah; b.bottom -= jumlah; }
      else if (b.bottom >= mulai) { b.bottom = Math.max(b.top, b.bottom - jumlah); }
      gabung(ws, b);
    });
  }

  // blok tanda tangan: jabatan (baris b), instansi (b+1), nama (b+3), NIP (b+4)
  function isiPejabat(ws, b) {
    var pj = (R.M.pejabat || []).slice(0, 3);
    var kolJab = [2, 3, 4], kolLain = [1, 3, 4];
    pj.forEach(function (p, i) {
      var nip = String(p.NIP || '').trim();
      if (/^\d/.test(nip)) nip = 'NIP. ' + nip;
      ws.getCell(b, kolJab[i]).value = p.Peran || null;
      ws.getCell(b + 1, kolLain[i]).value = p.Instansi || null;
      ws.getCell(b + 3, kolLain[i]).value = p.Nama || null;
      ws.getCell(b + 4, kolLain[i]).value = nip || null;
    });
  }

  // names = daftar petugas yang mengisi slot ini pada bulan tsb
  function isiSheet(ws, area, rows, ym, names) {
    var tugas = R.tugasArea(area);
    var p = ym.split('-'), n = R.jmlHari(ym);
    var byTgl = {}; rows.forEach(function (x) { byTgl[x.tanggal] = x; });
    function rec(d) { return byTgl[ym + '-' + R.pad(d)]; }
    function kolHari(d) { return 3 + d; }                         // hari 1 = kolom D

    var s = pindai(ws);
    // pekerjaan lebih banyak dari baris template -> tambah baris (sel gabungan dijaga)
    if (s.tugas.length && tugas.length > s.tugas.length) {
      tambahBaris(ws, s.tugas[s.tugas.length - 1], tugas.length - s.tugas.length);
      s = pindai(ws);
    }
    s.tugas.forEach(function (r, i) { if (i < tugas.length) ws.getCell(r, 1).value = i + 1; });

    ws.getCell(7, 4).value = R.BULAN[+p[1] - 1].toUpperCase() + ' ' + p[0];
    for (var d = 1; d <= 31; d++) ws.getCell(8, kolHari(d)).value = d <= n ? d : null;

    function tulisHari(r, fn) {
      for (var d = 1; d <= 31; d++) ws.getCell(r, kolHari(d)).value = d <= n ? fn(rec(d), d) : null;
    }
    s.tugas.forEach(function (r, i) {
      if (i >= tugas.length) {   // baris template berlebih -> dikosongkan
        ws.getCell(r, 1).value = null; ws.getCell(r, 2).value = null; ws.getCell(r, 3).value = null;
        tulisHari(r, function () { return null; });
        return;
      }
      ws.getCell(r, 2).value = tugas[i].Pekerjaan; ws.getCell(r, 3).value = tugas[i].Standar;
      tulisHari(r, function (x) { return !x ? null : x.libur ? 'X' : (x.tugas[i] === 'V' ? 'V' : null); });
    });

    // paraf otomatis: hari itu ada pekerjaan yang diceklis -> V (libur -> X)
    function parafOtomatis(x) {
      if (!x) return null;
      if (x.libur) return 'X';
      return (x.tugas || []).some(function (v) { return v === 'V'; }) ? 'V' : null;
    }
    if (s.petugas) tulisHari(s.petugas, parafOtomatis);
    if (s.pengawas) tulisHari(s.pengawas, parafOtomatis);

    // Nama & NIK dari petugas yang mengisi bulan itu (bukan pemegang slot sekarang)
    var nik = names.map(function (nm) {
      var pt = R.M.petugas.filter(function (x) { return x.Nama === nm; })[0];
      return pt && pt.NIK ? String(pt.NIK) : '';
    }).filter(Boolean).join(' / ');
    for (var rr = 2; rr <= 3; rr++) {
      for (var c = 20; c <= 40; c++) {
        if (ws.getCell(rr, c).value === ':') {
          ws.getCell(rr, c + 1).value = rr === 2 ? names.join(' / ') : nik;
          break;
        }
      }
    }

    // tanggal tanda tangan = tanggal 1 bulan berikutnya
    var nx = new Date(+p[0], +p[1], 1);
    for (var f = s.akhir; f <= ws.rowCount; f++) {
      var v = ws.getCell(f, 1).value;
      if (typeof v === 'string' && v.indexOf(R.C.KOTA) === 0) {
        ws.getCell(f, 1).value = R.C.KOTA + ', 1 ' + R.BULAN[nx.getMonth()] + ' ' + nx.getFullYear();
        isiPejabat(ws, f + 1);   // baris jabatan tepat di bawah baris tanggal
        break;
      }
    }
  }

  // ---------- perapihan akhir: garis tabel + font Calibri ----------
  function garis(ws, r1, r2, c1, c2) {
    var sisi = ['top', 'left', 'bottom', 'right'];
    for (var r = r1; r <= r2; r++) {
      for (var c = c1; c <= c2; c++) {
        var cell = ws.getCell(r, c);
        var b = Object.assign({}, cell.border || {});
        sisi.forEach(function (k) { if (!b[k]) b[k] = { style: 'thin' }; });
        cell.border = b;
      }
    }
  }

  // kotak: garis tepi luar saja (dipaksa penuh), isi dalam dibiarkan
  function kotak(ws, r1, r2, c1, c2) {
    for (var r = r1; r <= r2; r++) {
      for (var c = c1; c <= c2; c++) {
        var cell = ws.getCell(r, c);
        var b = Object.assign({}, cell.border || {});
        if (r === r1) b.top = { style: 'thin' };
        if (r === r2) b.bottom = { style: 'thin' };
        if (c === c1) b.left = { style: 'thin' };
        if (c === c2) b.right = { style: 'thin' };
        cell.border = b;
      }
    }
  }

  function calibri(f) {
    var o = Object.assign({}, f || {}, { name: 'Calibri', family: 2 });
    delete o.scheme;
    return o;
  }

  function kolHuruf(n) { var s = ''; while (n > 0) { var m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - m) / 26); } return s; }

  // logo BPS: tinggi 2,95 cm, ditaruh di tengah kotak A2:C6 (rata kiri-kanan & atas-bawah)
  function posisiLogo(ws) {
    var EMU_CM = 360000, EMU_PT = 12700, EMU_PX = 9525, MDW = 7.33;   // MDW = lebar 1 karakter (px) kolom Excel
    var tinggi = Math.round(2.95 * EMU_CM);
    var lebarKol = [1, 2, 3].map(function (c) { return Math.round((ws.getColumn(c).width || 8.43) * MDW * EMU_PX); });
    var boxW = lebarKol[0] + lebarKol[1] + lebarKol[2], boxH = 0, tinggiBaris = [];
    for (var r = 2; r <= 6; r++) { var h = Math.round((ws.getRow(r).height || 15) * EMU_PT); tinggiBaris.push(h); boxH += h; }
    ws.getImages().forEach(function (im) {
      var rg = im.range;
      if (!rg || !rg.tl || rg.tl.nativeRow > 5) return;                     // hanya gambar di bagian kepala
      var rasio = rg.ext && rg.ext.height ? rg.ext.width / rg.ext.height : 5.5424;
      var lebar = Math.round(tinggi * rasio);
      var offX = Math.max(0, Math.floor((boxW - lebar) / 2));
      var offY = Math.max(0, Math.floor((boxH - tinggi) / 2));
      var col = 0; while (col < 2 && offX >= lebarKol[col]) { offX -= lebarKol[col]; col++; }
      var row = 0; while (row < 4 && offY >= tinggiBaris[row]) { offY -= tinggiBaris[row]; row++; }
      rg.tl.nativeCol = col; rg.tl.nativeColOff = offX;
      rg.tl.nativeRow = 1 + row; rg.tl.nativeRowOff = offY;
      rg.br = undefined; rg.editAs = 'oneCell';
      rg.ext = { width: (lebar + 0.5) / EMU_PX, height: (tinggi + 0.5) / EMU_PX };
    });
  }

  function rapikan(ws, n) {
    n = n || 31;
    var gab = daftarMerge(ws);
    var lc0 = kolLabel(ws, gab);                      // kolom label NAMA di template (sebelum sel dilepas)
    var k = Math.max(0, 31 - n);                      // jumlah kolom hari yang tidak dipakai (bulan 30 hari = 1, Februari = 2/3)
    var akhirKol = 3 + n;                             // kolom hari terakhir (31 hari = AH)
    var lc = lc0 - k;                                 // blok identitas ikut bergeser ke kiri

    // kotak logo/instansi selalu satu gabungan A2:C6 (seperti sheet TOILET)
    gab = gab.filter(function (m) { return !(m.left === 1 && m.right === 3 && m.top >= 2 && m.bottom <= 6); });
    gab.push({ left: 1, right: 3, top: 2, bottom: 6 });
    // sesuaikan gabungan sel dengan jumlah hari
    gab = gab.map(function (m) {
      var o = { left: m.left, right: m.right, top: m.top, bottom: m.bottom };
      if (!k) return o;
      if (o.top >= 2 && o.bottom <= 5 && o.left >= lc0) { o.left -= k; o.right -= k; }        // blok identitas
      else if (o.top === 2 && o.left === 4 && o.bottom === 5) o.right = lc - 1;                // judul
      else if (o.right >= 34) o.right = akhirKol;                                              // baris selebar tabel
      return o;
    });
    lepasSemua(ws);                                   // kerja di sel biasa dulu, gabungkan lagi di akhir

    if (k) {
      // geser blok identitas (baris 2-5) ke kiri sejauh k kolom
      for (var rr = 2; rr <= 5; rr++) {
        for (var cc = lc0; cc <= 34; cc++) {
          var sc = ws.getCell(rr, cc), dc = ws.getCell(rr, cc - k);
          dc.value = sc.value; dc.style = Object.assign({}, sc.style);
        }
      }
      // buang kolom hari yang tidak ada (isi + garis)
      for (var r2 = 1; r2 <= ws.rowCount; r2++) {
        for (var c2 = akhirKol + 1; c2 <= 34; c2++) { var x = ws.getCell(r2, c2); x.value = null; x.style = {}; }
      }
      // area cetak ikut menyempit
      var pa = ws.pageSetup && ws.pageSetup.printArea;
      if (pa) ws.pageSetup.printArea = String(pa).replace(/:\$?[A-Z]+(\$?\d+)/, ':' + kolHuruf(akhirKol) + '$1');
    }

    // 0) kepala (baris 2-6): semua garis tepi dibuat penuh, tidak ada yang putus
    kotak(ws, 2, 6, 1, 3);                            // logo + nama instansi
    kotak(ws, 2, 5, 4, lc - 1);                       // judul
    kotak(ws, 2, 5, lc, akhirKol);                    // NAMA / NIK / RUANG / LANTAI
    for (var ri = 2; ri <= 5; ri++) kotak(ws, ri, ri, lc, akhirKol);   // garis pemisah tiap baris, penuh sampai kanan
    kotak(ws, 6, 6, 4, akhirKol);                     // "CHECKLIST KETUNTASAN KEGIATAN PER-HARI"
    ws.getRow(6).height = 33;                         // tinggi baris 6 selalu 33
    posisiLogo(ws);                                   // logo 2,95 cm di tengah kotak

    // 1) tabel utama: dari baris judul kolom sampai paraf pengawas
    var s = pindai(ws);
    var akhir = s.pengawas || s.petugas || s.akhir;
    if (akhir) garis(ws, 7, akhir, 1, akhirKol);

    // 2) tabel keterangan (X / PAGI / SIANG / SORE), kolom A..C
    var ketemu = false;
    for (var r = (akhir || 9) + 1; r <= ws.rowCount && !ketemu; r++) {
      for (var c = 1; c <= 3; c++) {
        var v = ws.getCell(r, c).value;
        if (typeof v === 'string' && v.trim().toUpperCase().indexOf('KETERANGAN') === 0) {
          garis(ws, r, r + 4, 1, 3); ketemu = true; break;
        }
      }
    }

    // 3) semua font -> Calibri
    ws.eachRow({ includeEmpty: true }, function (row) {
      row.eachCell({ includeEmpty: true }, function (cell) {
        var v = cell.value;
        if (v && typeof v === 'object' && v.richText) {
          cell.value = { richText: v.richText.map(function (rt) { return { text: rt.text, font: calibri(rt.font) }; }) };
        }
        if (cell.font || (cell.value !== null && cell.value !== undefined && cell.value !== '')) cell.font = calibri(cell.font);
      });
    });

    // 4) gabungkan kembali
    gab.forEach(function (r) { gabung(ws, r); });
  }

  // ---------- pembuat Excel RINGKAS (mengikuti gaya resmi template.xlsx: logo BPS, kop, & jarak TTD rapat) ----------
  var HARI_ID = ['Minggu', 'Senin', 'Selasa', 'Rabu', 'Kamis', 'Jumat', 'Sabtu'];
  var BLN_PENDEK = ['Jan', 'Feb', 'Mar', 'Apr', 'Mei', 'Jun', 'Jul', 'Agu', 'Sep', 'Okt', 'Nov', 'Des'];

  function tugasAman(area) {
    var a = R.areaDari(area);
    if (!a) return [];
    return R.M.tugas.filter(function (t) { return t.Kategori === a.Kategori; }).sort(function (x, y) { return x.No - y.No; });
  }

  function kategoriDari(area) {
    var a = R.areaDari(area);
    return a ? a.Kategori : area;
  }

  function nikDari(nama) {
    var pt = (R.M.petugas || []).filter(function (x) { return x.Nama === nama; })[0];
    return pt && pt.NIK ? String(pt.NIK) : '-';
  }

  function borderResmi() {
    var s = { style: 'thin', color: { argb: 'FF000000' } };
    return { top: s, left: s, bottom: s, right: s };
  }

  function gayaSel(cell, o) {
    if (o.font) cell.font = Object.assign({ name: 'Calibri', size: 11, color: { argb: 'FF000000' } }, o.font);
    if (o.fill) cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: o.fill } };
    if (o.border) cell.border = borderResmi();
    if (o.align) cell.alignment = Object.assign({ vertical: 'middle' }, o.align);
  }

  function blokMerge(ws, r1, c1, r2, c2, val, gaya) {
    if (val !== undefined) ws.getCell(r1, c1).value = val;
    for (var r = r1; r <= r2; r++) {
      for (var c = c1; c <= c2; c++) gayaSel(ws.getCell(r, c), gaya);
    }
    if (r1 !== r2 || c1 !== c2) ws.mergeCells(r1, c1, r2, c2);
  }

  // pasang logo BPS dari template.xlsx persis di tengah kotak (c1..c2, r1..r2) tanpa distorsi
  function pasangLogoKotak(ws, logoId, c1, c2, r1, r2) {
    if (logoId === null || logoId === undefined) return;
    var MDW = 7.33, PT_PX = 96 / 72;
    var lebarKol = [], boxW = 0;
    for (var c = c1; c <= c2; c++) {
      var wpx = (ws.getColumn(c).width || 8.43) * MDW;
      lebarKol.push(wpx); boxW += wpx;
    }
    var tinggiBaris = [], boxH = 0;
    for (var r = r1; r <= r2; r++) {
      var hpx = (ws.getRow(r).height || 15) * PT_PX;
      tinggiBaris.push(hpx); boxH += hpx;
    }
    var rasio = 420 / 87;   // dimensi asli logo BPS di template.xlsx
    var maxW = Math.max(40, boxW - 18), maxH = Math.max(20, boxH - 16);
    var imgW = maxW, imgH = imgW / rasio;
    if (imgH > maxH) { imgH = maxH; imgW = imgH * rasio; }
    var offX = Math.max(0, (boxW - imgW) / 2);
    var offY = Math.max(0, (boxH - imgH) / 2);
    var col = c1 - 1, i = 0;
    while (i < lebarKol.length - 1 && offX >= lebarKol[i]) { offX -= lebarKol[i]; col++; i++; }
    var row = r1 - 1, j = 0;
    while (j < tinggiBaris.length - 1 && offY >= tinggiBaris[j]) { offY -= tinggiBaris[j]; row++; j++; }
    ws.addImage(logoId, {
      tl: {
        col: col + (lebarKol[i] ? offX / lebarKol[i] : 0),
        row: row + (tinggiBaris[j] ? offY / tinggiBaris[j] : 0)
      },
      ext: { width: Math.round(imgW), height: Math.round(imgH) },
      editAs: 'oneCell'
    });
  }

  // blok Keterangan resmi (header merah #FF0000 persis template.xlsx)
  function blokKeteranganResmi(ws, startRow, cEnd, judul) {
    ws.getRow(startRow).height = 17;
    blokMerge(ws, startRow, 1, startRow, cEnd, judul, {
      font: { bold: true, size: 11, color: { argb: 'FFFFFFFF' } }, fill: 'FFFF0000', border: true, align: { horizontal: 'center' }
    });
    var isi = [
      ['V', 'SELESAI (100% TUNTAS)'],
      ['X', 'LIBUR'],
      ['PAGI', '07:00 - 10:00 WIB'],
      ['SIANG', '11:00 - 13:00 WIB'],
      ['SORE', '14:00 - 16:00 WIB']
    ];
    isi.forEach(function (it, idx) {
      var r = startRow + 1 + idx;
      ws.getRow(r).height = 18.5;
      blokMerge(ws, r, 1, r, 2, it[0], { font: { bold: true, size: 10 }, border: true, align: { horizontal: 'center' } });
      blokMerge(ws, r, 3, r, cEnd, it[1], { font: { bold: true, size: 10 }, border: true, align: { horizontal: 'center' } });
    });
  }

  // blok TTD rapat berdampingan persis gaya & tinggi baris template.xlsx (A:B | C | D:...)
  function blokTtdTemplate(ws, startRow, ranges, ym) {
    var p = ym.split('-');
    var nx = new Date(+p[0], +p[1], 1);
    var tglTtd = R.C.KOTA + ', 1 ' + R.BULAN[nx.getMonth()] + ' ' + nx.getFullYear();
    var pj = (R.M.pejabat || []).slice(0, 3);
    while (pj.length < 3) pj.push({ Peran: '', Nama: '', NIP: '', Instansi: '' });

    ws.getRow(startRow).height = 16;
    blokMerge(ws, startRow, ranges[0][0], startRow, ranges[2][1], tglTtd, {
      font: { bold: true, size: 11 }, align: { horizontal: 'center' }
    });

    ws.getRow(startRow + 1).height = 15;
    ws.getRow(startRow + 2).height = 32;
    ws.getRow(startRow + 3).height = 52;   // ruang tanda tangan persis template.xlsx
    ws.getRow(startRow + 4).height = 17.5;
    ws.getRow(startRow + 5).height = 17.5;

    pj.forEach(function (o, i) {
      var c1 = ranges[i][0], c2 = ranges[i][1];
      var nip = String(o.NIP || '').trim();
      if (/^\d/.test(nip)) nip = 'NIP. ' + nip;
      blokMerge(ws, startRow + 1, c1, startRow + 1, c2, o.Peran || '', {
        font: { bold: true, size: 11 }, align: { horizontal: 'center', wrapText: true }
      });
      blokMerge(ws, startRow + 2, c1, startRow + 2, c2, o.Instansi || '', {
        font: { bold: true, size: 11 }, align: { horizontal: 'center', vertical: 'top', wrapText: true }
      });
      blokMerge(ws, startRow + 4, c1, startRow + 4, c2, o.Nama || '', {
        font: { bold: true, underline: true, size: 11 }, align: { horizontal: 'center', wrapText: true }
      });
      blokMerge(ws, startRow + 5, c1, startRow + 5, c2, nip || '', {
        font: { bold: true, size: 11 }, align: { horizontal: 'center', wrapText: true }
      });
    });
  }

  // Kumpulkan rekap data 1 petugas pada bulan ym
  function hitungRekapPetugas(nama, rows, ym) {
    var n = R.jmlHari(ym);
    var areaMap = {}, areaList = [];
    function daftarArea(areaName, katName) {
      if (!areaName || areaMap[areaName]) return;
      areaMap[areaName] = 1;
      areaList.push({ Area: areaName, Kategori: katName || kategoriDari(areaName), Label: pendek(katName || kategoriDari(areaName)) });
    }
    (R.M.area || []).forEach(function (a) { if (a.Petugas === nama) daftarArea(a.Area, a.Kategori); });
    rows.forEach(function (r) { if (r.oleh === nama) daftarArea(r.area, kategoriDari(r.area)); });

    var byKey = {};
    rows.forEach(function (r) {
      var milik = r.oleh ? r.oleh === nama : !!areaMap[r.area];
      if (milik && areaMap[r.area]) byKey[r.area + '|' + r.tanggal] = r;
    });

    var perArea = areaList.map(function (a) {
      return {
        area: a.Area, label: a.Label, tugas: tugasAman(a.Area),
        hari: {}, aktif: 0, libur: 0, done: 0, total: 0
      };
    });

    var hariList = [];
    var hariAktif = 0, hariLibur = 0, totDone = 0, totTarget = 0, totFoto = 0;

    for (var d = 1; d <= n; d++) {
      var tgl = ym + '-' + R.pad(d);
      var aktifA = [], liburA = [], belumA = [], kurangDetail = [], catList = [];
      var dayDone = 0, dayTotal = 0, dayFoto = 0;

      perArea.forEach(function (pa) {
        var rec = byKey[pa.area + '|' + tgl];
        var tLen = pa.tugas.length;
        if (!rec) {
          pa.hari[d] = { st: 'kosong', done: 0, total: tLen, foto: 0 };
          belumA.push(pa.label);
          return;
        }
        var fCnt = (rec.foto || []).length;
        dayFoto += fCnt;
        if (rec.libur) {
          pa.hari[d] = { st: 'libur', done: 0, total: tLen, foto: fCnt };
          pa.libur++;
          liburA.push(pa.label);
          return;
        }
        var done = 0, missed = [];
        for (var i = 0; i < tLen; i++) {
          if (rec.tugas && rec.tugas[i] === 'V') done++;
          else missed.push(pa.tugas[i].Pekerjaan);
        }
        if (done > 0 || fCnt > 0) {
          var st = (tLen > 0 && done >= tLen) ? 'penuh' : 'sebagian';
          pa.hari[d] = { st: st, done: done, total: tLen, foto: fCnt };
          pa.aktif++; pa.done += done; pa.total += tLen;
          aktifA.push(pa.label);
          dayDone += done; dayTotal += tLen;
          if (missed.length) {
            kurangDetail.push(pa.label + ' (' + missed.slice(0, 2).join(', ') + (missed.length > 2 ? ', +' + (missed.length - 2) + ' lagi' : '') + ')');
          }
          if (rec.catatan) catList.push(rec.catatan);
        } else {
          pa.hari[d] = { st: 'kosong', done: 0, total: tLen, foto: 0 };
          belumA.push(pa.label);
        }
      });

      var statusHari = 'kosong', ket = '-';
      if (aktifA.length > 0) {
        hariAktif++;
        perArea.forEach(function (pa) {
          if (pa.hari[d].st === 'kosong') dayTotal += pa.tugas.length;
        });
        totDone += dayDone; totTarget += dayTotal; totFoto += dayFoto;
        if (dayTotal > 0 && dayDone >= dayTotal) {
          statusHari = 'penuh';
          ket = catList.length ? catList.join('; ') : 'Tuntas';
        } else {
          statusHari = 'sebagian';
          var bag = [];
          if (kurangDetail.length) bag.push('Belum: ' + kurangDetail.join('; '));
          if (belumA.length) bag.push('Belum diisi: ' + belumA.join(', '));
          if (catList.length) bag.push(catList.join('; '));
          ket = bag.join(' | ') || 'Sebagian';
        }
      } else if (liburA.length > 0) {
        hariLibur++;
        totFoto += dayFoto;
        statusHari = 'libur';
        ket = 'Hari Libur';
      }

      hariList.push({
        d: d, tgl: tgl, status: statusHari,
        ruangan: aktifA.join(', '),
        done: dayDone, total: dayTotal, foto: dayFoto, ket: ket
      });
    }

    var pct = totTarget > 0 ? Math.round((totDone / totTarget) * 1000) / 10 : 0;
    return {
      nama: nama, nik: nikDari(nama),
      areas: perArea, hari: hariList,
      hariAktif: hariAktif, hariLibur: hariLibur,
      totDone: totDone, totTarget: totTarget, totFoto: totFoto, pct: pct
    };
  }

  // Sheet RINGKASAN SEMUA bergaya resmi template.xlsx (Logo BPS + kop kotak + TTD rapat)
  function buatSheetRingkasan(wb, rekaps, ym, logoId) {
    var p = ym.split('-');
    var labelBln = R.BULAN[+p[1] - 1].toUpperCase() + ' ' + p[0];
    var ws = wb.addWorksheet('RINGKASAN SEMUA', {
      pageSetup: { paperSize: 9, orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 1 }
    });
    ws.pageSetup.margins = { left: 0.35, right: 0.35, top: 0.45, bottom: 0.45, header: 0.25, footer: 0.25 };
    [6, 24, 20, 44, 11, 11, 15, 12, 12, 18].forEach(function (w, i) { ws.getColumn(i + 1).width = w; });

    ws.getRow(1).height = 12;
    for (var hr = 2; hr <= 5; hr++) ws.getRow(hr).height = 21;
    ws.getRow(6).height = 33;

    // Kop resmi: A2:C6 Logo BPS | D2:G5 Judul | H2:J5 Identitas | D6:J6 Subjudul
    blokMerge(ws, 2, 1, 6, 3, '', { font: { bold: true }, border: true, align: { horizontal: 'center' } });
    pasangLogoKotak(ws, logoId, 1, 3, 2, 6);
    blokMerge(ws, 2, 4, 5, 7, 'REKAPITULASI LAPORAN BULANAN PPPK\nBPS PROVINSI KEPULAUAN BANGKA BELITUNG', {
      font: { bold: true, size: 15 }, border: true, align: { horizontal: 'center', wrapText: true }
    });
    var infoKanan = [
      ['PERIODE', ': ' + labelBln],
      ['PETUGAS', ': ' + rekaps.length + ' Orang'],
      ['UNIT', ': Tim Kerja Umum'],
      ['KOTA', ': ' + R.C.KOTA]
    ];
    infoKanan.forEach(function (it, idx) {
      var rr = 2 + idx;
      blokMerge(ws, rr, 8, rr, 8, it[0], { font: { bold: true, size: 11 }, border: true, align: { horizontal: 'left' } });
      blokMerge(ws, rr, 9, rr, 10, it[1], { font: { bold: true, size: 11 }, border: true, align: { horizontal: 'left' } });
    });
    blokMerge(ws, 6, 4, 6, 10, 'REKAP KETUNTASAN KEGIATAN PER-PETUGAS', {
      font: { bold: true, size: 14 }, border: true, align: { horizontal: 'center' }
    });

    var hdr = ['NO', 'NAMA PETUGAS', 'NIK', 'RUANGAN YANG DIKERJAKAN', 'HARI AKTIF', 'HARI LIBUR', 'TUGAS SELESAI', 'TUNTAS', 'BUKTI FOTO', 'KETERANGAN'];
    ws.getRow(7).height = 28;
    hdr.forEach(function (h, i) {
      ws.getCell(7, i + 1).value = h;
      gayaSel(ws.getCell(7, i + 1), { font: { bold: true, size: 11 }, fill: 'FFF1F5F9', border: true, align: { horizontal: 'center', wrapText: true } });
    });

    var sumAktif = 0, sumLibur = 0, sumDone = 0, sumTarget = 0, sumFoto = 0;
    rekaps.forEach(function (rk, idx) {
      var r = 8 + idx;
      var ruangStr = rk.areas.map(function (a) { return a.label; }).join(', ') || '-';
      var ket = rk.hariAktif === 0 ? 'Belum ada laporan' : (rk.pct >= 95 ? 'Sangat Baik' : (rk.pct >= 80 ? 'Baik' : 'Perlu Perhatian'));
      sumAktif += rk.hariAktif; sumLibur += rk.hariLibur;
      sumDone += rk.totDone; sumTarget += rk.totTarget; sumFoto += rk.totFoto;

      ws.getRow(r).height = Math.max(24, Math.min(48, 14 + Math.ceil(ruangStr.length / 40) * 13));
      var vals = [
        idx + 1, rk.nama, rk.nik, ruangStr, rk.hariAktif, rk.hariLibur,
        rk.totTarget ? (rk.totDone + ' / ' + rk.totTarget) : '-',
        rk.totTarget ? (rk.pct + '%') : '-',
        rk.totFoto + ' foto', ket
      ];
      vals.forEach(function (v, ci) {
        var cell = ws.getCell(r, ci + 1);
        cell.value = v;
        if (ci === 1) gayaSel(cell, { font: { bold: true, size: 11 }, border: true, align: { horizontal: 'left', wrapText: true } });
        else if (ci === 3) gayaSel(cell, { font: { size: 10.5 }, border: true, align: { horizontal: 'left', wrapText: true } });
        else if (ci === 7 && rk.totTarget) {
          gayaSel(cell, { font: { bold: true, size: 11 }, border: true, align: { horizontal: 'center' } });
        } else {
          gayaSel(cell, { font: { size: 11 }, border: true, align: { horizontal: 'center', wrapText: true } });
        }
      });
    });

    var rTot = 8 + rekaps.length;
    var avgA = rekaps.length ? (Math.round((sumAktif / rekaps.length) * 10) / 10) : 0;
    var avgL = rekaps.length ? (Math.round((sumLibur / rekaps.length) * 10) / 10) : 0;
    var allPct = sumTarget ? (Math.round((sumDone / sumTarget) * 1000) / 10) + '%' : '-';
    ws.getRow(rTot).height = 24;
    blokMerge(ws, rTot, 1, rTot, 4, 'TOTAL / RATA-RATA KESELURUHAN', {
      font: { bold: true, size: 11 }, fill: 'FFF1F5F9', border: true, align: { horizontal: 'center' }
    });
    [avgA + ' hari', avgL + ' hari', sumTarget ? (sumDone + ' / ' + sumTarget) : '-', allPct, sumFoto + ' foto', sumTarget ? 'Tuntas' : '-'].forEach(function (v, i) {
      var cell = ws.getCell(rTot, 5 + i);
      cell.value = v;
      gayaSel(cell, { font: { bold: true, size: 11 }, fill: 'FFF1F5F9', border: true, align: { horizontal: 'center' } });
    });

    // Blok TTD rapat sejajar (A:C | D | E:G) persis proporsi template.xlsx
    blokTtdTemplate(ws, rTot + 2, [[1, 3], [4, 4], [5, 7]], ym);
    ws.pageSetup.printArea = 'A1:J' + (rTot + 8);
  }

  // Sheet MATRIKS per petugas: KLON LANGSUNG dari RUANG KERJA 1 di template.xlsx!
  // -> Logo BPS, kop resmi, kolom 1..31, Keterangan merah, & blok TTD rapat 100% IDENTIK template!
  function buatSheetMatriksDariTemplate(wb, src, rk, ym, dipakai) {
    var p = ym.split('-'), n = R.jmlHari(ym);
    var labelBln = R.BULAN[+p[1] - 1].toUpperCase() + ' ' + p[0];
    var ws = klonSheet(wb, src);
    ws.name = namaUnik(rk.nama, dipakai);

    var s = pindai(ws);
    var jmlRuang = Math.max(1, rk.areas.length);
    if (s.tugas.length && jmlRuang > s.tugas.length) {
      tambahBaris(ws, s.tugas[s.tugas.length - 1], jmlRuang - s.tugas.length);
      s = pindai(ws);
    } else if (s.tugas.length && jmlRuang < s.tugas.length) {
      hapusBaris(ws, s.tugas[jmlRuang], s.tugas.length - jmlRuang);
      s = pindai(ws);
    }

    // Kop & Identitas (sama persis posisi template.xlsx)
    ws.getCell(2, 4).value = 'REKAPITULASI CHECKLIST KEBERSIHAN HARIAN\nPPPK BPS PROVINSI KEPULAUAN BANGKA BELITUNG';
    ws.getCell(6, 4).value = 'REKAP KETUNTASAN KEGIATAN PER-HARI';
    ws.getCell(7, 2).value = 'RUANGAN YANG DIKERJAKAN';
    ws.getCell(7, 3).value = 'RINGKASAN KEGIATAN';
    ws.getCell(7, 4).value = labelBln;

    // Isi blok identitas kanan atas (NAMA / NIK / RUANG / BULAN)
    var lc = kolLabel(ws);
    ws.getCell(4, lc).value = 'RUANG';
    ws.getCell(5, lc).value = 'BULAN';
    for (var rr = 2; rr <= 5; rr++) {
      for (var cc = 20; cc <= 40; cc++) {
        if (ws.getCell(rr, cc).value === ':') {
          ws.getCell(rr, cc + 1).value = rr === 2 ? rk.nama : (rr === 3 ? rk.nik : (rr === 4 ? rk.areas.length + ' Ruangan' : labelBln));
          break;
        }
      }
    }

    // Tanggal 1..n
    for (var d = 1; d <= 31; d++) ws.getCell(8, 3 + d).value = d <= n ? d : null;

    // Isi baris ruangan
    s.tugas.forEach(function (r, idx) {
      if (idx >= rk.areas.length) {
        ws.getCell(r, 1).value = null; ws.getCell(r, 2).value = null; ws.getCell(r, 3).value = null;
        for (var d0 = 1; d0 <= 31; d0++) ws.getCell(r, 3 + d0).value = null;
        return;
      }
      var pa = rk.areas[idx];
      var pctA = pa.total > 0 ? Math.round((pa.done / pa.total) * 100) + '%' : '-';
      ws.getCell(r, 1).value = idx + 1;
      ws.getCell(r, 2).value = pa.label;
      ws.getCell(r, 3).value = pa.tugas.length + ' pekerjaan · ' + pa.aktif + ' hari aktif' + (pa.total ? ' (' + pctA + ')' : '');
      for (var d1 = 1; d1 <= 31; d1++) {
        var val = null;
        if (d1 <= n) {
          var h = pa.hari[d1];
          val = h.st === 'penuh' ? 'V' : (h.st === 'libur' ? 'X' : (h.st === 'sebagian' ? (h.done + '/' + h.total) : null));
        }
        var dc = ws.getCell(r, 3 + d1);
        dc.value = val;
        if (typeof val === 'string' && val.indexOf('/') >= 0) {
          dc.font = Object.assign({}, dc.font || {}, { name: 'Calibri', size: 10, bold: true });
        }
      }
    });

    // Paraf petugas & pengawas otomatis
    function parafHari(d) {
      var h = rk.hari[d - 1];
      if (!h) return null;
      return (h.status === 'penuh' || h.status === 'sebagian') ? 'V' : (h.status === 'libur' ? 'X' : null);
    }
    if (s.petugas) for (var dp = 1; dp <= 31; dp++) ws.getCell(s.petugas, 3 + dp).value = dp <= n ? parafHari(dp) : null;
    if (s.pengawas) for (var dg = 1; dg <= 31; dg++) ws.getCell(s.pengawas, 3 + dg).value = dg <= n ? parafHari(dg) : null;

    // Perbarui judul Keterangan + tanggal TTD + 3 Pejabat (jarak rapat bawaan template!)
    var nx = new Date(+p[0], +p[1], 1);
    var barisTtdAkhir = ws.rowCount;
    for (var f = (s.pengawas || s.akhir) + 1; f <= ws.rowCount; f++) {
      var v = ws.getCell(f, 1).value;
      if (typeof v === 'string' && v.trim().toUpperCase().indexOf('KETERANGAN') === 0) {
        ws.getCell(f, 1).value = 'KETERANGAN & JADWAL KONTROL HARIAN';
      } else if (typeof v === 'string' && v.indexOf(R.C.KOTA) === 0) {
        ws.getCell(f, 1).value = R.C.KOTA + ', 1 ' + R.BULAN[nx.getMonth()] + ' ' + nx.getFullYear();
        isiPejabat(ws, f + 1);
        barisTtdAkhir = f + 6;
        break;
      }
    }

    // Rapikan kop, trim ke n hari, border penuh, posisi logo 2,95 cm, font Calibri!
    if (ws.pageSetup) ws.pageSetup.printArea = 'A1:AH' + barisTtdAkhir;
    rapikan(ws, n);
  }

  // Sheet LOG HARIAN per petugas bergaya resmi template.xlsx (Logo BPS + kop kotak + Keterangan merah + TTD rapat)
  function buatSheetLogHarian(wb, rk, ym, dipakai, logoId) {
    var p = ym.split('-');
    var labelBln = R.BULAN[+p[1] - 1].toUpperCase() + ' ' + p[0];
    var blnPendek = BLN_PENDEK[+p[1] - 1];
    var ws = wb.addWorksheet(namaUnik(rk.nama, dipakai), {
      pageSetup: { paperSize: 9, orientation: 'portrait', fitToPage: true, fitToWidth: 1, fitToHeight: 1 }
    });
    ws.pageSetup.margins = { left: 0.35, right: 0.35, top: 0.4, bottom: 0.4, header: 0.2, footer: 0.2 };
    [6, 26, 40, 15, 14, 12, 30].forEach(function (w, i) { ws.getColumn(i + 1).width = w; });

    ws.getRow(1).height = 12;
    for (var hr = 2; hr <= 5; hr++) ws.getRow(hr).height = 21;
    ws.getRow(6).height = 33;

    // Kop resmi: A2:B6 Logo BPS | C2:E5 Judul | F2:G5 Identitas | C6:G6 Subjudul
    blokMerge(ws, 2, 1, 6, 2, '', { font: { bold: true }, border: true, align: { horizontal: 'center' } });
    pasangLogoKotak(ws, logoId, 1, 2, 2, 6);
    blokMerge(ws, 2, 3, 5, 5, 'REKAP LAPORAN HARIAN PPPK\nBPS PROVINSI KEPULAUAN BANGKA BELITUNG', {
      font: { bold: true, size: 14 }, border: true, align: { horizontal: 'center', wrapText: true }
    });
    var info = [
      ['NAMA', ': ' + rk.nama],
      ['NIK', ': ' + rk.nik],
      ['RUANG', ': ' + rk.areas.length + ' Ruangan'],
      ['BULAN', ': ' + labelBln]
    ];
    info.forEach(function (it, idx) {
      var rr = 2 + idx;
      blokMerge(ws, rr, 6, rr, 6, it[0], { font: { bold: true, size: 11 }, border: true, align: { horizontal: 'left' } });
      blokMerge(ws, rr, 7, rr, 7, it[1], { font: { bold: true, size: 11 }, border: true, align: { horizontal: 'left' } });
    });
    blokMerge(ws, 6, 3, 6, 7, 'REKAP KETUNTASAN KEGIATAN PER-HARI', {
      font: { bold: true, size: 13 }, border: true, align: { horizontal: 'center' }
    });

    var hdr = ['NO', 'HARI, TANGGAL', 'RUANGAN YANG DIKERJAKAN', 'TUGAS SELESAI', 'STATUS', 'BUKTI FOTO', 'KETERANGAN'];
    ws.getRow(7).height = 26;
    hdr.forEach(function (h, i) {
      ws.getCell(7, i + 1).value = h;
      gayaSel(ws.getCell(7, i + 1), { font: { bold: true, size: 11 }, fill: 'FFF1F5F9', border: true, align: { horizontal: 'center', wrapText: true } });
    });

    rk.hari.forEach(function (h, idx) {
      var r = 8 + idx;
      var dt = new Date(+p[0], +p[1] - 1, h.d);
      var tglTeks = HARI_ID[dt.getDay()] + ', ' + R.pad(h.d) + ' ' + blnPendek + ' ' + p[0];
      var pctH = h.total ? Math.round((h.done / h.total) * 100) : 0;
      var progTeks = h.status === 'penuh' || h.status === 'sebagian' ? (h.done + ' / ' + h.total + ' (' + pctH + '%)') : '-';
      var stTeks = h.status === 'penuh' ? 'V (Selesai)' : (h.status === 'sebagian' ? 'Sebagian' : (h.status === 'libur' ? 'X (Libur)' : '-'));
      var fotoTeks = h.foto > 0 ? (h.foto + ' foto') : '-';

      var maxLen = Math.max(h.ruangan.length / 36, h.ket.length / 28);
      ws.getRow(r).height = Math.max(20, Math.min(46, 12 + Math.ceil(maxLen || 1) * 12));

      ws.getCell(r, 1).value = h.d; gayaSel(ws.getCell(r, 1), { font: { size: 10.5 }, border: true, align: { horizontal: 'center' } });
      ws.getCell(r, 2).value = tglTeks; gayaSel(ws.getCell(r, 2), { font: { size: 10.5 }, border: true, align: { horizontal: 'left' } });
      ws.getCell(r, 3).value = h.ruangan || '-'; gayaSel(ws.getCell(r, 3), { font: { size: 10.5 }, border: true, align: { horizontal: h.ruangan ? 'left' : 'center', wrapText: true } });
      ws.getCell(r, 4).value = progTeks; gayaSel(ws.getCell(r, 4), { font: { size: 10.5, bold: h.status === 'sebagian' }, border: true, align: { horizontal: 'center' } });

      ws.getCell(r, 5).value = stTeks;
      if (h.status === 'penuh') gayaSel(ws.getCell(r, 5), { font: { bold: true, size: 10.5, color: { argb: 'FF15803D' } }, border: true, align: { horizontal: 'center' } });
      else if (h.status === 'libur') gayaSel(ws.getCell(r, 5), { font: { bold: true, size: 10.5, color: { argb: 'FFDC2626' } }, border: true, align: { horizontal: 'center' } });
      else if (h.status === 'sebagian') gayaSel(ws.getCell(r, 5), { font: { bold: true, size: 10.5, color: { argb: 'FFB45309' } }, border: true, align: { horizontal: 'center' } });
      else gayaSel(ws.getCell(r, 5), { font: { size: 10.5, color: { argb: 'FF64748B' } }, border: true, align: { horizontal: 'center' } });

      ws.getCell(r, 6).value = fotoTeks; gayaSel(ws.getCell(r, 6), { font: { size: 10.5 }, border: true, align: { horizontal: 'center' } });
      ws.getCell(r, 7).value = h.ket; gayaSel(ws.getCell(r, 7), { font: { size: 10.5 }, border: true, align: { horizontal: h.ket === '-' ? 'center' : 'left', wrapText: true } });
    });

    var rSum = 8 + rk.hari.length;
    ws.getRow(rSum).height = 24;
    blokMerge(ws, rSum, 1, rSum, 3, 'REKAP ' + labelBln + ':  ' + rk.hariAktif + ' Hari Kerja  |  ' + rk.hariLibur + ' Hari Libur', {
      font: { bold: true, size: 11 }, fill: 'FFF1F5F9', border: true, align: { horizontal: 'left' }
    });
    var sumVals = [
      rk.totTarget ? (rk.totDone + ' / ' + rk.totTarget) : '-',
      rk.totTarget ? (rk.pct + '%') : '-',
      rk.totFoto + ' foto',
      rk.hariAktif ? (rk.pct >= 95 ? 'Sangat Baik' : (rk.pct >= 80 ? 'Baik' : 'Perlu Perhatian')) : 'Belum ada data'
    ];
    sumVals.forEach(function (v, i) {
      var c = ws.getCell(rSum, 4 + i);
      c.value = v;
      gayaSel(c, { font: { bold: true, size: 11 }, fill: 'FFF1F5F9', border: true, align: { horizontal: 'center' } });
    });

    // Keterangan merah + TTD rapat berdampingan persis template.xlsx (A:B | C | D:F)
    blokKeteranganResmi(ws, rSum + 2, 3, 'KETERANGAN & JADWAL KONTROL');
    blokTtdTemplate(ws, rSum + 9, [[1, 2], [3, 3], [4, 6]], ym);
    ws.pageSetup.printArea = 'A1:G' + (rSum + 15);
  }

  function buatExcelRingkas(ym, petugas, mode) {
    var wb = new ExcelJS.Workbook();
    return Promise.all([
      fetch(R.C.TEMPLATE).then(function (r) { if (!r.ok) throw new Error('template.xlsx tidak ditemukan'); return r.arrayBuffer(); }),
      R.apiGet({ action: 'bulan', ym: ym })
    ]).then(function (hasil) {
      if (hasil[1] && hasil[1].ok === false) throw new Error(hasil[1].error || 'Gagal memuat data bulanan');
      var rows = (hasil[1] && hasil[1].rows) || [];
      var daftar = [];
      if (petugas) {
        daftar = [petugas];
      } else {
        (R.M.petugas || []).forEach(function (p) { if (p.Nama && daftar.indexOf(p.Nama) < 0) daftar.push(p.Nama); });
        rows.forEach(function (r) { if (r.oleh && daftar.indexOf(r.oleh) < 0) daftar.push(r.oleh); });
      }
      if (!daftar.length) throw new Error('Belum ada data petugas untuk direkap');

      return wb.xlsx.load(hasil[0]).then(function () {
        var rekaps = daftar.map(function (nm) { return hitungRekapPetugas(nm, rows, ym); });
        var tplSheets = wb.worksheets.slice();
        var src = tplSheets.filter(function (w) { return kunci(namaArea(w)) === 'RUANG KERJA 1'; })[0] || tplSheets[0];
        var imgs = src && src.getImages ? src.getImages() : [];
        var logoId = imgs.length ? imgs[0].imageId : null;

        var dipakai = {};
        if (!petugas) {
          buatSheetRingkasan(wb, rekaps, ym, logoId);
          dipakai['RINGKASAN SEMUA'] = 1;
        }
        rekaps.forEach(function (rk) {
          if (mode === 'matriks') buatSheetMatriksDariTemplate(wb, src, rk, ym, dipakai);
          else buatSheetLogHarian(wb, rk, ym, dipakai, logoId);
        });

        // Buang semua sheet bawaan template.xlsx agar tersisa hanya hasil rekap
        tplSheets.forEach(function (ws) { wb.removeWorksheet(ws.id); });
        return wb.xlsx.writeBuffer();
      });
    }).then(function (buffer) {
      var p = ym.split('-');
      var awalan = mode === 'matriks' ? 'REKAP_MATRIKS_PPPK_' : 'REKAP_LOG_HARIAN_PPPK_';
      return {
        buffer: buffer,
        nama: awalan + R.BULAN[+p[1] - 1].toUpperCase() + '_' + p[0] + (petugas ? '_' + petugas.replace(/\s+/g, '_') : '') + '.xlsx'
      };
    });
  }

  // ym = '2026-03', petugas = '' (semua) atau nama petugas, mode = 'log' | 'matriks' | 'detail'
  R.buatExcel = function (ym, petugas, mode) {
    if (mode === 'log' || mode === 'matriks') {
      return buatExcelRingkas(ym, petugas, mode);
    }
    var wb = new ExcelJS.Workbook();
    return Promise.all([
      fetch(R.C.TEMPLATE).then(function (r) { if (!r.ok) throw new Error('template.xlsx tidak ditemukan'); return r.arrayBuffer(); }),
      R.apiGet({ action: 'bulan', ym: ym })
    ]).then(function (hasil) {
      var rows = hasil[1].rows || [];
      return wb.xlsx.load(hasil[0]).then(function () {
        var pasangan = [];   // { ws, a (data area), baruKat }
        var terpakai = {};   // id sheet yang sudah dipasangkan
        var sudah = {};      // nama area yang sudah punya sheet

        wb.worksheets.forEach(function (ws) { ws._lama = [namaArea(ws)]; });

        // 1) cocokkan sheet template dengan area (nama lengkap, terpotong 31 huruf, atau nama pendek)
        function cocokkan(tes) {
          R.M.area.forEach(function (a) {
            if (sudah[a.Area]) return;
            var ws = wb.worksheets.filter(function (w) { return !terpakai[w.id] && tes(w, a); })[0];
            if (!ws) return;
            terpakai[ws.id] = 1; sudah[a.Area] = 1;
            ws._lama.push(a.Area);
            pasangan.push({ ws: ws, a: a });
          });
        }
        cocokkan(function (w, a) { return kunci(namaArea(w)) === kunci(a.Area); });
        cocokkan(function (w, a) { return kunci(a.Area).slice(0, 31) === kunci(namaArea(w)); });
        cocokkan(function (w, a) { return kunci(pendek(namaArea(w))) === kunci(pendek(a.Area)); });

        // 2) ruangan/slot yang belum punya sheet -> klon sheet sejenis.
        //    Kategori yang belum punya template sama sekali (ruangan baru dari admin) memakai
        //    bentuk RUANG KERJA (bukan TOILET); judul & label disesuaikan di langkah 4.
        R.M.area.forEach(function (a) {
          if (sudah[a.Area]) return;
          var proto = pasangan.filter(function (x) { return x.a.Kategori === a.Kategori; })[0];
          var baruKat = proto ? !!proto.baruKat : true;
          if (!proto) {
            proto = pasangan.filter(function (x) { return x.a.Kategori === 'RUANG KERJA'; })[0]
              || pasangan.filter(function (x) { return !/TOILET/i.test(x.a.Kategori); })[0];
          }
          var src = proto ? proto.ws : wb.worksheets[0];
          if (!src) return;
          sudah[a.Area] = 1;
          pasangan.push({ ws: klonSheet(wb, src), a: a, baruKat: baruKat });
        });

        // 3) buang sheet yang tidak dipakai / bukan milik petugas terpilih, isi sisanya
        var simpanSheet = [];
        var buang = wb.worksheets.filter(function (ws) { return !pasangan.some(function (x) { return x.ws === ws; }); });
        pasangan.forEach(function (x) {
          var rA = rows.filter(function (r) { return r.area === x.a.Area; });
          var names = pemilikBulan(rA, x.a.Petugas);
          if (petugas && names.indexOf(petugas) < 0) { buang.push(x.ws); return; }
          x.names = names; x.rA = rA; simpanSheet.push(x);
        });
        buang.forEach(function (ws) { wb.removeWorksheet(ws.id); });
        if (!simpanSheet.length) throw new Error('Tidak ada ruangan untuk dipilih');

        // 4) beri nama sheet pendek & unik (lewat nama sementara supaya tidak bentrok)
        simpanSheet.forEach(function (x, i) { x.ws.name = '~tmp' + i; });
        var dipakai = {};
        simpanSheet.forEach(function (x) {
          x.nama = namaUnik(x.a.Area, dipakai);
          x.ws.name = x.nama;
          perbaruiJudul(x.ws, x.nama);
          if (x.baruKat) judulKategori(x.ws, x.a.Kategori || x.a.Area);   // judul + label "RUANG" untuk ruangan baru
          isiSheet(x.ws, x.a.Area, x.rA, ym, x.names);
          rapikan(x.ws, R.jmlHari(ym));        // kepala, kolom sesuai jumlah hari, logo, tinggi baris 6, font Calibri
        });
        return wb.xlsx.writeBuffer();
      });
    }).then(function (buffer) {
      var p = ym.split('-');
      return { buffer: buffer, nama: 'CHECKLIST_PEKERJAAN_PPPK_' + R.BULAN[+p[1] - 1].toUpperCase() + '_' + p[0] + (petugas ? '_' + petugas.replace(/\s+/g, '_') : '') + '.xlsx' };
    });
  };
})();
