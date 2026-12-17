/* RAPIH1900 - pembuat Laporan PDF pegawai (mengikuti kop, logo BPS, keterangan merah, & TTD rapat template.xlsx). */
(function () {
  var R = window.R, $ = R.$;
  var HARI_ID = ['Minggu', 'Senin', 'Selasa', 'Rabu', 'Kamis', 'Jumat', 'Sabtu'];
  var BLN_PENDEK = ['Jan', 'Feb', 'Mar', 'Apr', 'Mei', 'Jun', 'Jul', 'Agu', 'Sep', 'Okt', 'Nov', 'Des'];
  var cacheLogo = null;

  // Muat logo BPS (logobps.png) ke dataURL PNG + ukuran asli agar rasio presisi
  function muatLogoBps() {
    if (cacheLogo) return Promise.resolve(cacheLogo);
    var srcList = (R.C.LOGO || ['logobps.png']).slice();
    return new Promise(function (resolve) {
      var idx = 0;
      function coba() {
        if (idx >= srcList.length) { resolve(null); return; }
        var img = new Image();
        img.crossOrigin = 'anonymous';
        img.onload = function () {
          try {
            var w = img.naturalWidth || img.width, h = img.naturalHeight || img.height;
            var c = document.createElement('canvas');
            c.width = w; c.height = h;
            c.getContext('2d').drawImage(img, 0, 0, w, h);
            cacheLogo = { dataUrl: c.toDataURL('image/png'), w: w, h: h };
            c.width = c.height = 0;
            resolve(cacheLogo);
          } catch (e) { coba(); }
        };
        img.onerror = coba;
        img.src = encodeURI(srcList[idx++]);
      }
      coba();
    });
  }

  // Kop resmi BPS (A4 Landscape: lebar cetak 281 mm, margin 8 mm) -> persis proporsi template.xlsx
  function gambarKop(doc, logo, judulBaris1, judulBaris2, subJudul, infoRows, logoW) {
    var M = 8, Y = 8;
    var W_INFO = 70;
    var W_LOGO = logoW || 78;
    var W_JUDUL = 281 - W_LOGO - W_INFO;            // total selalu 281 mm
    var H_ATAS = 20, H_SUB = 8;                     // total kop = 28 mm (y: 8..36)

    doc.setDrawColor(0);
    doc.setTextColor(0);
    doc.setLineWidth(0.25);

    // 1) Kotak Logo BPS kiri
    doc.rect(M, Y, W_LOGO, H_ATAS + H_SUB);
    if (logo && logo.dataUrl) {
      var rasio = logo.w / logo.h;
      var maxW = W_LOGO - 8, maxH = H_ATAS + H_SUB - 6;
      var lw = maxW, lh = lw / rasio;
      if (lh > maxH) { lh = maxH; lw = lh * rasio; }
      doc.addImage(logo.dataUrl, 'PNG', M + (W_LOGO - lw) / 2, Y + (H_ATAS + H_SUB - lh) / 2, lw, lh);
    } else {
      doc.setFont('helvetica', 'bold'); doc.setFontSize(9);
      doc.text('BPS PROVINSI KEP.\nBANGKA BELITUNG', M + W_LOGO / 2, Y + 13, { align: 'center' });
    }

    // 2) Kotak Judul Tengah
    var xJ = M + W_LOGO;
    doc.rect(xJ, Y, W_JUDUL, H_ATAS);
    doc.setFont('helvetica', 'bold');
    var fsJudul = judulBaris1.length > 60 ? 8.8 : (judulBaris1.length > 42 ? 10 : 11.2);
    doc.setFontSize(fsJudul);
    var barisJudul = doc.splitTextToSize(judulBaris1, W_JUDUL - 6);
    var yT = barisJudul.length >= 3 ? Y + 5.2 : (barisJudul.length === 2 ? Y + 6.5 : Y + 8.5);
    doc.text(barisJudul, xJ + W_JUDUL / 2, yT, { align: 'center' });
    if (judulBaris2) {
      doc.setFontSize(barisJudul.length >= 3 ? 8.5 : 9.2);
      doc.text(judulBaris2, xJ + W_JUDUL / 2, Y + H_ATAS - 3.6, { align: 'center' });
    }

    // 3) Kotak Identitas Kanan (70 x 20 mm, 4 baris x 5 mm)
    var xI = xJ + W_JUDUL;
    var rowH = H_ATAS / 4;
    doc.setFont('helvetica', 'bold'); doc.setFontSize(8.5);
    for (var i = 0; i < 4; i++) {
      var ry = Y + i * rowH;
      doc.rect(xI, ry, W_INFO, rowH);
      var item = infoRows[i] || ['', ''];
      doc.text(String(item[0] || ''), xI + 2, ry + 3.6);
      doc.text(':', xI + 15.5, ry + 3.6);
      var valTeks = String(item[1] || '');
      if (valTeks.length > 26) valTeks = valTeks.slice(0, 23) + '...';
      doc.text(valTeks, xI + 18, ry + 3.6);
    }

    // 4) Subjudul baris 6 (sejajar penuh dengan kolom kanan tabel)
    doc.rect(xJ, Y + H_ATAS, W_JUDUL + W_INFO, H_SUB);
    doc.setFont('helvetica', 'bold'); doc.setFontSize(10.5);
    doc.text(subJudul, xJ + (W_JUDUL + W_INFO) / 2, Y + H_ATAS + 5.3, { align: 'center' });

    return Y + H_ATAS + H_SUB;   // 36 mm -> tabel mulai tepat menempel di kop
  }

  // Kotak Keterangan merah (#FF0000) + Blok TTD 3 pejabat rapat (persis proporsi template.xlsx)
  function gambarKeteranganDanTtd(doc, yStart, ym, judulKet) {
    var M = 8, pageH = doc.internal.pageSize.getHeight();
    var y = yStart + 4;
    var butuhTinggi = 64;   // 24 mm keterangan + 5 mm jarak + 35 mm TTD
    if (y + butuhTinggi > pageH - 8) {
      doc.addPage();
      y = 14;
    }

    // 1) Keterangan & Jadwal Kontrol (lebar 92 mm di kiri, kepala merah #FF0000)
    var kW = 92, kLeft = 26, kH = 4.8;
    doc.setLineWidth(0.22);
    doc.setDrawColor(0);
    doc.setFillColor(255, 0, 0);
    doc.rect(M, y, kW, kH + 0.6, 'FD');
    doc.setTextColor(255, 255, 255);
    doc.setFont('helvetica', 'bold'); doc.setFontSize(8);
    doc.text(judulKet || 'KETERANGAN & JADWAL KONTROL', M + kW / 2, y + 3.8, { align: 'center' });

    doc.setTextColor(0);
    var ketIsi = [
      ['X', 'LIBUR'],
      ['PAGI', '07:00 - 10:00 WIB'],
      ['SIANG', '11:00 - 13:00 WIB'],
      ['SORE', '14:00 - 16:00 WIB']
    ];
    ketIsi.forEach(function (it, idx) {
      var ry = y + (kH + 0.6) + idx * kH;
      doc.rect(M, ry, kLeft, kH);
      doc.rect(M + kLeft, ry, kW - kLeft, kH);
      doc.setFont('helvetica', 'bold'); doc.setFontSize(7.8);
      doc.text(it[0], M + kLeft / 2, ry + 3.3, { align: 'center' });
      doc.text(it[1], M + kLeft + (kW - kLeft) / 2, ry + 3.3, { align: 'center' });
    });

    // 2) Blok TTD 3 Pejabat rapat berdampingan (lebar total 186 mm = 3 x 62 mm, nol celah kosong)
    var yTtd = y + (kH + 0.6) + ketIsi.length * kH + 5;
    var p = ym.split('-');
    var nx = new Date(+p[0], +p[1], 1);
    var tglTtd = R.C.KOTA + ', 1 ' + R.BULAN[nx.getMonth()] + ' ' + nx.getFullYear();
    var pj = (R.M.pejabat || []).slice(0, 3);
    while (pj.length < 3) pj.push({ Peran: '', Nama: '', NIP: '', Instansi: '' });

    var colW = 62;
    doc.setFont('helvetica', 'bold'); doc.setFontSize(8.5);
    doc.text(tglTtd, M + (colW * 3) / 2, yTtd, { align: 'center' });

    pj.forEach(function (o, i) {
      var cx = M + i * colW + colW / 2;
      var nip = String(o.NIP || '').trim();
      if (/^\d/.test(nip)) nip = 'NIP. ' + nip;
      doc.setFont('helvetica', 'bold'); doc.setFontSize(8.5);
      doc.text(String(o.Peran || ''), cx, yTtd + 4.8, { align: 'center' });
      doc.setFontSize(8);
      var instLines = doc.splitTextToSize(String(o.Instansi || ''), colW - 4);
      doc.text(instLines, cx, yTtd + 9, { align: 'center' });

      var nama = String(o.Nama || '');
      var yNama = yTtd + 26;
      doc.setFontSize(8.5);
      doc.text(nama, cx, yNama, { align: 'center' });
      if (nama) {
        var tw = doc.getTextWidth(nama);
        doc.setLineWidth(0.2);
        doc.line(cx - tw / 2, yNama + 0.8, cx + tw / 2, yNama + 0.8);
      }
      doc.setFontSize(8);
      doc.text(nip, cx, yNama + 4.5, { align: 'center' });
    });
  }

  // ---------- Format 1: Ringkas - Log Harian (hanya tanggal & pekerjaan yang dilaporkan) ----------
  function renderLogPdf(doc, rk, ym, logo) {
    var p = ym.split('-');
    var labelBln = R.BULAN[+p[1] - 1].toUpperCase() + ' ' + p[0];
    var blnPendek = BLN_PENDEK[+p[1] - 1];
    var startY = gambarKop(
      doc, logo,
      'REKAP LAPORAN HARIAN PPPK',
      'BPS PROVINSI KEPULAUAN BANGKA BELITUNG',
      'REKAP HASIL LAPORAN KEGIATAN HARIAN',
      [
        ['NAMA', rk.nama],
        ['NIK', rk.nik],
        ['RUANG', (rk.ruangLapor.length || rk.areas.length) + ' Ruangan'],
        ['BULAN', labelBln]
      ]
    );

    var body = [];
    if (!rk.logRows.length) {
      body.push([{ content: 'Belum ada laporan kegiatan pada bulan ' + labelBln + '.', colSpan: 5, styles: { halign: 'center', fontStyle: 'italic', textColor: [71, 85, 105] } }]);
    } else {
      rk.logRows.forEach(function (item, idx) {
        var dt = new Date(+p[0], +p[1] - 1, item.d);
        var tglTeks = HARI_ID[dt.getDay()] + ', ' + R.pad(item.d) + ' ' + blnPendek + ' ' + p[0];
        var ringkas = item.libur
          ? (item.foto > 0 ? 'Libur · ' + item.foto + ' foto' : 'Libur (X)')
          : ((item.jml ? item.jml + ' kegiatan' : 'Foto bukti') + (item.foto > 0 ? ' · ' + item.foto + ' foto' : ''));
        body.push([
          idx + 1,
          tglTeks,
          { content: item.ruangan, styles: { fontStyle: item.libur ? 'normal' : 'bold', halign: item.libur ? 'center' : 'left' } },
          { content: item.pekerjaan, styles: item.libur ? { fontStyle: 'bold', halign: 'center', textColor: [220, 38, 38] } : { halign: 'left' } },
          { content: ringkas, styles: item.libur ? { fontStyle: 'bold', halign: 'center', textColor: [220, 38, 38] } : { halign: 'center' } }
        ]);
      });
    }
    body.push([
      {
        content: 'TOTAL LAPORAN ' + labelBln + ':  ' + rk.hariAktif + ' Hari Melapor  |  ' + rk.hariLibur + ' Hari Libur  |  ' + rk.totKegiatan + ' Kegiatan Dilakukan',
        colSpan: 4,
        styles: { fontStyle: 'bold', fillColor: [241, 245, 249], halign: 'left' }
      },
      {
        content: rk.totFoto + ' foto bukti',
        styles: { fontStyle: 'bold', fillColor: [241, 245, 249], halign: 'center' }
      }
    ]);

    doc.autoTable({
      startY: startY,
      margin: { left: 8, right: 8, top: 8, bottom: 8 },
      theme: 'grid',
      head: [['NO', 'HARI, TANGGAL', 'RUANGAN', 'PEKERJAAN YANG DILAKUKAN', 'JUMLAH & FOTO']],
      body: body,
      styles: { font: 'helvetica', fontSize: 8.5, textColor: [0, 0, 0], lineColor: [0, 0, 0], lineWidth: 0.2, cellPadding: 2.2, valign: 'middle' },
      headStyles: { fillColor: [241, 245, 249], textColor: [0, 0, 0], fontStyle: 'bold', halign: 'center', lineWidth: 0.25 },
      columnStyles: {
        0: { cellWidth: 11, halign: 'center' },
        1: { cellWidth: 38, halign: 'left' },
        2: { cellWidth: 44, halign: 'left' },
        3: { cellWidth: 146, halign: 'left' },
        4: { cellWidth: 42, halign: 'center' }
      }
    });

    gambarKeteranganDanTtd(doc, doc.lastAutoTable.finalY, ym, 'KETERANGAN & JADWAL KONTROL');
  }

  // ---------- Format 2: Ringkas - Matriks Ruangan (1 halaman ruangan x tanggal 1..n, V/X) ----------
  function renderMatriksPdf(doc, rk, ym, logo) {
    var p = ym.split('-'), n = R.jmlHari(ym);
    var labelBln = R.BULAN[+p[1] - 1].toUpperCase() + ' ' + p[0];
    var startY = gambarKop(
      doc, logo,
      'REKAPITULASI CHECKLIST KEBERSIHAN HARIAN',
      'PPPK BPS PROVINSI KEPULAUAN BANGKA BELITUNG',
      'REKAP HASIL LAPORAN KEGIATAN PER-HARI',
      [
        ['NAMA', rk.nama],
        ['NIK', rk.nik],
        ['RUANG', rk.areas.length + ' Ruangan'],
        ['BULAN', labelBln]
      ],
      94
    );

    var head1 = [
      { content: 'NO', rowSpan: 2, styles: { cellPadding: { top: 1.5, bottom: 1.5, left: 0.6, right: 0.6 } } },
      { content: 'RUANGAN YANG DIKERJAKAN', rowSpan: 2 },
      { content: 'RINGKASAN LAPORAN', rowSpan: 2 },
      { content: labelBln, colSpan: n }
    ];
    var head2 = [];
    var dayHeadStyle = { fontSize: 7.5, cellPadding: { top: 1.5, bottom: 1.5, left: 0.25, right: 0.25 }, halign: 'center' };
    for (var d = 1; d <= n; d++) head2.push({ content: String(d), styles: dayHeadStyle });

    var body = [];
    if (!rk.areas.length) {
      body.push([{ content: 'Belum ada ruangan yang ditugaskan.', colSpan: 3 + n, styles: { halign: 'center', fontStyle: 'italic' } }]);
    } else {
      rk.areas.forEach(function (pa, idx) {
        var row = [
          idx + 1,
          { content: pa.label, styles: { fontStyle: 'bold', halign: 'left' } },
          { content: pa.aktif ? (pa.aktif + ' hari melapor · ' + pa.done + ' kegiatan') : 'Belum ada laporan', styles: { halign: 'left' } }
        ];
        for (var d1 = 1; d1 <= n; d1++) {
          var h = pa.hari[d1];
          var val = (h.st === 'penuh' || h.st === 'sebagian') ? 'V' : (h.st === 'libur' ? 'X' : '');
          row.push({ content: val, styles: { fontStyle: 'bold', halign: 'center' } });
        }
        body.push(row);
      });
    }

    ['PARAF PETUGAS', 'PARAF PENGAWAS'].forEach(function (lbl) {
      var prow = [{ content: lbl, colSpan: 3, styles: { fontStyle: 'bold', halign: 'center', fillColor: [241, 245, 249] } }];
      rk.hari.forEach(function (h) {
        prow.push({ content: h.status === 'aktif' ? 'V' : (h.status === 'libur' ? 'X' : ''), styles: { fontStyle: 'bold', halign: 'center' } });
      });
      body.push(prow);
    });

    var dayW = (281 - 94) / n;   // >= 6.03 mm per kolom hari (31 hari) agar angka 10..31 selalu 1 baris lega
    var colStyles = {
      0: { cellWidth: 8, halign: 'center', cellPadding: { top: 1.6, bottom: 1.6, left: 0.6, right: 0.6 } },
      1: { cellWidth: 44, halign: 'left' },
      2: { cellWidth: 42, halign: 'left' }
    };
    for (var c = 0; c < n; c++) {
      colStyles[3 + c] = { cellWidth: dayW, halign: 'center', fontSize: 7.5, cellPadding: { top: 1.6, bottom: 1.6, left: 0.25, right: 0.25 } };
    }

    doc.autoTable({
      startY: startY,
      margin: { left: 8, right: 8, top: 8, bottom: 8 },
      theme: 'grid',
      head: [head1, head2],
      body: body,
      styles: { font: 'helvetica', fontSize: 7.8, textColor: [0, 0, 0], lineColor: [0, 0, 0], lineWidth: 0.2, cellPadding: 1.8, valign: 'middle' },
      headStyles: { fillColor: [255, 255, 255], textColor: [0, 0, 0], fontStyle: 'bold', halign: 'center', lineWidth: 0.25 },
      columnStyles: colStyles
    });

    gambarKeteranganDanTtd(doc, doc.lastAutoTable.finalY, ym, 'KETERANGAN & JADWAL KONTROL HARIAN');
  }

  // ---------- Format 3: Lengkap - Detail per Pekerjaan (1 halaman per ruangan, persis template.xlsx) ----------
  function renderDetailPdf(doc, rk, ym, logo) {
    var p = ym.split('-'), n = R.jmlHari(ym);
    var labelBln = R.BULAN[+p[1] - 1].toUpperCase() + ' ' + p[0];
    if (!rk.areas.length) throw new Error('Belum ada ruangan untuk ' + rk.nama);

    var dayW = (281 - 94) / n;   // >= 6.03 mm per kolom hari (31 hari) agar angka 10..31 selalu 1 baris lega
    var colStyles = {
      0: { cellWidth: 8, halign: 'center', cellPadding: { top: 1.4, bottom: 1.4, left: 0.6, right: 0.6 } },
      1: { cellWidth: 47, halign: 'left' },
      2: { cellWidth: 39, halign: 'left' }
    };
    for (var c = 0; c < n; c++) {
      colStyles[3 + c] = { cellWidth: dayW, halign: 'center', fontSize: 7.5, cellPadding: { top: 1.4, bottom: 1.4, left: 0.25, right: 0.25 } };
    }

    rk.areas.forEach(function (pa, aIdx) {
      if (aIdx > 0) doc.addPage();
      var startY = gambarKop(
        doc, logo,
        'CHECKLIST KEBERSIHAN ' + pa.label.toUpperCase(),
        'PPPK BPS PROVINSI KEPULAUAN BANGKA BELITUNG',
        'CHECKLIST KETUNTASAN KEGIATAN PER-HARI',
        [
          ['NAMA', rk.nama],
          ['NIK', rk.nik],
          ['RUANG', pa.label],
          ['BULAN', labelBln]
        ],
        94
      );

      var head1 = [
        { content: 'NO', rowSpan: 2, styles: { cellPadding: { top: 1.5, bottom: 1.5, left: 0.6, right: 0.6 } } },
        { content: 'JENIS PEKERJAAN', rowSpan: 2 },
        { content: 'STANDARD KEBERSIHAN', rowSpan: 2 },
        { content: labelBln, colSpan: n }
      ];
      var head2 = [];
      var dayHeadStyle = { fontSize: 7.5, cellPadding: { top: 1.5, bottom: 1.5, left: 0.25, right: 0.25 }, halign: 'center' };
      for (var d = 1; d <= n; d++) head2.push({ content: String(d), styles: dayHeadStyle });

      var body = [];
      pa.tugas.forEach(function (t, ti) {
        var row = [
          ti + 1,
          { content: t.Pekerjaan, styles: { fontStyle: 'bold', halign: 'left' } },
          { content: t.Standar, styles: { halign: 'left' } }
        ];
        for (var d1 = 1; d1 <= n; d1++) {
          var h = pa.hari[d1];
          var val = h.st === 'libur' ? 'X' : (h.tugas && h.tugas[ti] === 'V' ? 'V' : '');
          row.push({ content: val, styles: { fontStyle: 'bold', halign: 'center' } });
        }
        body.push(row);
      });

      ['PARAF PETUGAS', 'PARAF PENGAWAS'].forEach(function (lbl) {
        var prow = [{ content: lbl, colSpan: 3, styles: { fontStyle: 'bold', halign: 'center', fillColor: [241, 245, 249] } }];
        for (var d2 = 1; d2 <= n; d2++) {
          var h2 = pa.hari[d2];
          var pv = (h2.st === 'penuh' || h2.st === 'sebagian') ? 'V' : (h2.st === 'libur' ? 'X' : '');
          prow.push({ content: pv, styles: { fontStyle: 'bold', halign: 'center' } });
        }
        body.push(prow);
      });

      doc.autoTable({
        startY: startY,
        margin: { left: 8, right: 8, top: 8, bottom: 8 },
        theme: 'grid',
        head: [head1, head2],
        body: body,
        styles: { font: 'helvetica', fontSize: 7.4, textColor: [0, 0, 0], lineColor: [0, 0, 0], lineWidth: 0.2, cellPadding: 1.5, valign: 'middle' },
        headStyles: { fillColor: [255, 255, 255], textColor: [0, 0, 0], fontStyle: 'bold', halign: 'center', lineWidth: 0.25 },
        columnStyles: colStyles
      });

      gambarKeteranganDanTtd(doc, doc.lastAutoTable.finalY, ym, 'KETERANGAN & JADWAL KONTROL ' + pa.label.toUpperCase());
    });
  }

  // ---------- Halaman 1 (Admin - Semua Petugas): RINGKASAN SEMUA ----------
  function renderRingkasanPdf(doc, rekaps, ym, logo) {
    var p = ym.split('-');
    var labelBln = R.BULAN[+p[1] - 1].toUpperCase() + ' ' + p[0];
    var startY = gambarKop(
      doc, logo,
      'REKAPITULASI LAPORAN BULANAN PPPK',
      'BPS PROVINSI KEPULAUAN BANGKA BELITUNG',
      'REKAP HASIL LAPORAN KEGIATAN HARIAN',
      [
        ['PERIODE', labelBln],
        ['PETUGAS', rekaps.length + ' Orang'],
        ['UNIT', 'Tim Kerja Umum'],
        ['KOTA', R.C.KOTA]
      ]
    );

    var sumAktif = 0, sumLibur = 0, sumKeg = 0, sumFoto = 0;
    var body = rekaps.map(function (rk, idx) {
      var ruangStr = rk.ruangLapor.length ? rk.ruangLapor.join(', ') : '-';
      sumAktif += rk.hariAktif; sumLibur += rk.hariLibur;
      sumKeg += rk.totKegiatan; sumFoto += rk.totFoto;
      return [
        idx + 1,
        { content: rk.nama, styles: { fontStyle: 'bold', halign: 'left' } },
        rk.nik,
        { content: ruangStr, styles: { halign: rk.ruangLapor.length ? 'left' : 'center' } },
        rk.hariAktif + ' hari',
        rk.hariLibur + ' hari',
        rk.totKegiatan + ' kegiatan',
        rk.totFoto + ' foto'
      ];
    });
    body.push([
      { content: 'TOTAL KESELURUHAN', colSpan: 4, styles: { fontStyle: 'bold', fillColor: [241, 245, 249], halign: 'center' } },
      { content: sumAktif + ' hari', styles: { fontStyle: 'bold', fillColor: [241, 245, 249], halign: 'center' } },
      { content: sumLibur + ' hari', styles: { fontStyle: 'bold', fillColor: [241, 245, 249], halign: 'center' } },
      { content: sumKeg + ' kegiatan', styles: { fontStyle: 'bold', fillColor: [241, 245, 249], halign: 'center' } },
      { content: sumFoto + ' foto', styles: { fontStyle: 'bold', fillColor: [241, 245, 249], halign: 'center' } }
    ]);

    doc.autoTable({
      startY: startY,
      margin: { left: 8, right: 8, top: 8, bottom: 8 },
      theme: 'grid',
      head: [['NO', 'NAMA PETUGAS', 'NIK', 'RUANGAN YANG DILAPORKAN', 'HARI MELAPOR', 'HARI LIBUR', 'TOTAL KEGIATAN', 'BUKTI FOTO']],
      body: body,
      styles: { font: 'helvetica', fontSize: 8.2, textColor: [0, 0, 0], lineColor: [0, 0, 0], lineWidth: 0.2, cellPadding: 2, valign: 'middle' },
      headStyles: { fillColor: [241, 245, 249], textColor: [0, 0, 0], fontStyle: 'bold', halign: 'center', lineWidth: 0.25 },
      columnStyles: {
        0: { cellWidth: 10, halign: 'center' },
        1: { cellWidth: 38, halign: 'left' },
        2: { cellWidth: 36, halign: 'center' },
        3: { cellWidth: 101, halign: 'left' },
        4: { cellWidth: 24, halign: 'center' },
        5: { cellWidth: 20, halign: 'center' },
        6: { cellWidth: 28, halign: 'center' },
        7: { cellWidth: 24, halign: 'center' }
      }
    });

    // TTD 3 pejabat rapat di bawah tabel Ringkasan (tanpa kotak Keterangan)
    var y = doc.lastAutoTable.finalY + 7;
    var pageH = doc.internal.pageSize.getHeight();
    if (y + 38 > pageH - 8) { doc.addPage(); y = 16; }
    var M = 8, colW = 62;
    var nx = new Date(+p[0], +p[1], 1);
    var tglTtd = R.C.KOTA + ', 1 ' + R.BULAN[nx.getMonth()] + ' ' + nx.getFullYear();
    var pj = (R.M.pejabat || []).slice(0, 3);
    while (pj.length < 3) pj.push({ Peran: '', Nama: '', NIP: '', Instansi: '' });

    doc.setTextColor(0); doc.setDrawColor(0);
    doc.setFont('helvetica', 'bold'); doc.setFontSize(8.5);
    doc.text(tglTtd, M + (colW * 3) / 2, y, { align: 'center' });
    pj.forEach(function (o, i) {
      var cx = M + i * colW + colW / 2;
      var nip = String(o.NIP || '').trim();
      if (/^\d/.test(nip)) nip = 'NIP. ' + nip;
      doc.setFont('helvetica', 'bold'); doc.setFontSize(8.5);
      doc.text(String(o.Peran || ''), cx, y + 4.8, { align: 'center' });
      doc.setFontSize(8);
      doc.text(doc.splitTextToSize(String(o.Instansi || ''), colW - 4), cx, y + 9, { align: 'center' });
      var nama = String(o.Nama || ''), yNama = y + 26;
      doc.setFontSize(8.5); doc.text(nama, cx, yNama, { align: 'center' });
      if (nama) { var tw = doc.getTextWidth(nama); doc.setLineWidth(0.2); doc.line(cx - tw / 2, yNama + 0.8, cx + tw / 2, yNama + 0.8); }
      doc.setFontSize(8); doc.text(nip, cx, yNama + 4.5, { align: 'center' });
    });
  }

  // API publik: R.buatPdf(ym, petugas, mode) -> petugas '' = semua petugas (untuk Admin), atau nama spesifik
  R.buatPdf = function (ym, petugas, mode) {
    if (!ym || !/^\d{4}-\d{2}$/.test(ym)) return Promise.reject(new Error('Pilih bulan terlebih dahulu'));
    var jsPDF = window.jspdf && window.jspdf.jsPDF;
    if (!jsPDF) return Promise.reject(new Error('Library PDF belum termuat. Periksa koneksi lalu refresh.'));

    return Promise.all([
      R.apiGet({ action: 'bulan', ym: ym }),
      muatLogoBps()
    ]).then(function (hasil) {
      if (hasil[0] && hasil[0].ok === false) throw new Error(hasil[0].error || 'Gagal memuat data bulanan');
      var rows = (hasil[0] && hasil[0].rows) || [];
      var logo = hasil[1];
      var daftar = [];
      if (petugas) {
        daftar = [petugas];
      } else {
        (R.M.petugas || []).forEach(function (p) { if (p.Nama && daftar.indexOf(p.Nama) < 0) daftar.push(p.Nama); });
        rows.forEach(function (r) { if (r.oleh && daftar.indexOf(r.oleh) < 0) daftar.push(r.oleh); });
      }
      if (!daftar.length) throw new Error('Belum ada data petugas untuk direkap');

      var rekaps = daftar.map(function (nm) { return R.hitungRekapPetugas(nm, rows, ym); });
      var doc = new jsPDF({ orientation: 'landscape', unit: 'mm', format: 'a4' });
      if (typeof doc.autoTable !== 'function') throw new Error('Plugin tabel PDF belum termuat. Coba refresh halaman.');

      var halamanTerisi = false;
      if (!petugas && (mode === 'log' || mode === 'matriks')) {
        renderRingkasanPdf(doc, rekaps, ym, logo);
        halamanTerisi = true;
      }

      if (mode === 'detail') {
        var adaRuang = rekaps.some(function (rk) { return rk.areas.length > 0; });
        if (!adaRuang) throw new Error('Belum ada ruangan untuk dipilih');
        rekaps.forEach(function (rk) {
          if (!rk.areas.length) return;
          if (halamanTerisi) doc.addPage();
          renderDetailPdf(doc, rk, ym, logo);
          halamanTerisi = true;
        });
      } else {
        rekaps.forEach(function (rk) {
          if (halamanTerisi) doc.addPage();
          if (mode === 'matriks') renderMatriksPdf(doc, rk, ym, logo);
          else renderLogPdf(doc, rk, ym, logo);
          halamanTerisi = true;
        });
      }

      var p = ym.split('-');
      var awalan = mode === 'matriks' ? 'REKAP_MATRIKS_PPPK_' : (mode === 'detail' ? 'CHECKLIST_PEKERJAAN_PPPK_' : 'REKAP_LOG_HARIAN_PPPK_');
      var namaFile = awalan + R.BULAN[+p[1] - 1].toUpperCase() + '_' + p[0] + (petugas ? '_' + petugas.replace(/\s+/g, '_') : '') + '.pdf';
      doc.save(namaFile);
      return { nama: namaFile };
    });
  };

  // ---------- UI Dialog Unduh PDF untuk Pegawai ----------
  var DESK_PDF = {
    log: 'Menampilkan daftar tanggal, ruangan, dan seluruh pekerjaan yang telah Anda lakukan (ringkas tanpa baris kosong).',
    matriks: 'Merangkum seluruh ruangan Anda dalam 1 halaman tabel tanggal 1–31 (tanda V / X) sesuai template resmi.',
    detail: 'Rincian lengkap setiap butir pekerjaan per ruangan (1 halaman per ruangan) persis seperti template resmi.'
  };

  var btnBuka = $('btnPdfPegawai');
  var dlg = $('dlgPdf');
  if (btnBuka && dlg) {
    btnBuka.onclick = function () {
      var nama = $('selNama').value;
      if (!nama) { R.toast('Pilih nama Anda dulu'); return; }
      $('pdfNama').textContent = nama;
      var tgl = $('selTanggal').value || R.hariIni();
      $('pdfBulan').value = tgl.slice(0, 7);
      $('pdfInfo').textContent = '';
      $('pdfDesc').textContent = DESK_PDF[$('pdfMode').value] || '';
      dlg.showModal();
    };
    $('pdfMode').onchange = function () { $('pdfDesc').textContent = DESK_PDF[this.value] || ''; };
    $('pdfBatal').onclick = function () { dlg.close(); };
    $('formPdf').onsubmit = function (e) {
      e.preventDefault();
      var nama = $('selNama').value;
      var ym = $('pdfBulan').value;
      var mode = $('pdfMode').value;
      var btn = $('pdfUnduh');
      btn.disabled = true;
      $('pdfInfo').style.color = 'var(--sub)';
      $('pdfInfo').textContent = 'Menyusun file PDF...';
      R.buatPdf(ym, nama, mode).then(function (f) {
        $('pdfInfo').textContent = '';
        dlg.close();
        R.toast('✔ PDF berhasil diunduh');
      }).catch(function (err) {
        $('pdfInfo').style.color = '';
        $('pdfInfo').textContent = '❌ ' + (err.message || 'Gagal membuat PDF');
      }).then(function () {
        btn.disabled = false;
      });
    };
  }
})();
