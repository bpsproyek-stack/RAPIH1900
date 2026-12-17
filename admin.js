/* RAPIH1900 - panel admin (klik logo BPS). */
(function () {
  var R = window.R, $ = R.$, esc = R.esc;
  var pass = '';

  // ---------- login ----------
  $('logoBtn').onclick = function () { $('adminPass').value = ''; $('loginErr').textContent = ''; $('dlgLogin').showModal(); $('adminPass').focus(); };
  $('loginBatal').onclick = function () { $('dlgLogin').close(); };
  $('formLogin').onsubmit = function (e) {
    e.preventDefault();
    $('loginErr').textContent = 'Memeriksa...';
    R.apiPost({ action: 'adminCek', adminPin: $('adminPass').value }).then(function (r) {
      if (!r.ok) { $('loginErr').textContent = r.error || 'Password salah'; return; }
      pass = $('adminPass').value; $('dlgLogin').close(); buka();
    }).catch(function () { $('loginErr').textContent = 'Gagal terhubung'; });
  };
  $('adminTutup').onclick = function () { $('admin').hidden = true; pass = ''; R.refreshNama(); };

  function buka() { $('admin').hidden = false; tab('petugas'); hitungLaporan(); }
  document.querySelectorAll('.admintabs button').forEach(function (b) { b.onclick = function () { tab(b.dataset.at); }; });
  function tab(t) {
    document.querySelectorAll('.admintabs button').forEach(function (b) { b.classList.toggle('active', b.dataset.at === t); });
    ['petugas', 'tugas', 'laporan', 'pejabat', 'unduh', 'simpan'].forEach(function (x) { $('at-' + x).hidden = x !== t; });
    ({ petugas: viewPetugas, tugas: viewTugas, laporan: viewLaporan, pejabat: viewPejabat, unduh: viewUnduh, simpan: viewSimpan })[t]();
  }
  function post(body) { body.adminPin = pass; return R.apiPost(body); }

  // ---------- petugas ----------
  function viewPetugas() {
    var h = '<button class="primary" id="btnTambah">+ Tambah PPPK</button><div class="card">';
    if (!R.M.petugas.length) h += '<div class="kosong">Belum ada data petugas PPPK. Klik "+ Tambah PPPK" untuk menambahkan.</div>';
    R.M.petugas.forEach(function (p) {
      var ar = R.M.area.filter(function (a) { return a.Petugas === p.Nama; }).map(function (a) { return a.Kategori; });
      h += '<div class="prow"><div><b>' + esc(p.Nama) + '</b><small>NIK: ' + esc(p.NIK || '-') + '</small><small>' + (ar.length ? esc(ar.join(', ')) : 'belum ada ruangan') + '</small></div>' +
        '<div class="paksi"><button class="kecil" data-ed="' + esc(p.Nama) + '">Ubah</button><button class="kecil bahaya" data-del="' + esc(p.Nama) + '">Hapus</button></div></div>';
    });
    $('at-petugas').innerHTML = h + '</div><div id="formPetugas"></div>';
    $('btnTambah').onclick = function () { formPetugas(null); };
    $('at-petugas').querySelectorAll('[data-ed]').forEach(function (b) { b.onclick = function () { formPetugas(b.dataset.ed); }; });
    $('at-petugas').querySelectorAll('[data-del]').forEach(function (b) {
      b.onclick = function () {
        if (!confirm('Hapus ' + b.dataset.del + '? Ruangannya jadi kosong (data harian tetap tersimpan).')) return;
        post({ action: 'petugasHapus', nama: b.dataset.del }).then(segarkan);
      };
    });
  }
  function formPetugas(nama) {
    var p = R.M.petugas.filter(function (x) { return x.Nama === nama; })[0] || { Nama: '', NIK: '' };
    var h = '<div class="card form"><b>' + (nama ? 'Ubah ' + esc(nama) : 'Tambah PPPK') + '</b>' +
      '<label>Nama<input id="fNama" value="' + esc(p.Nama) + '"' + (nama ? ' readonly' : '') + '></label>' +
      '<label>NIK<input id="fNik" value="' + esc(p.NIK) + '" inputmode="numeric"></label><b>Ruangan yang dikerjakan</b><div class="areagrid">';
    var kats = [];
    R.M.tugas.forEach(function (t) { if (kats.indexOf(t.Kategori) < 0) kats.push(t.Kategori); });
    kats.forEach(function (k) {
      var slot = R.M.area.filter(function (a) { return a.Kategori === k; });
      var milik = nama && slot.some(function (a) { return a.Petugas === nama; });
      var lain = slot.filter(function (a) { return a.Petugas && a.Petugas !== nama; }).map(function (a) { return a.Petugas; });
      h += '<label><input type="checkbox" value="' + esc(k) + '"' + (milik ? ' checked' : '') + '><span class="areatext"><b>' + esc(k) + '</b>' + (lain.length ? '<small>' + esc(lain.join(', ')) + '</small>' : '') + '</span></label>';
    });
    $('formPetugas').innerHTML = h + '</div><button class="primary" id="fSimpan">Simpan</button></div>';
    $('fSimpan').onclick = function () {
      var areas = [].map.call($('formPetugas').querySelectorAll('.areagrid input:checked'), function (c) { return c.value; });
      if (!$('fNama').value.trim()) { R.toast('Nama wajib diisi'); return; }
      post({ action: 'petugasSimpan', nama: $('fNama').value, nik: $('fNik').value, areas: areas })
        .then(function (r) { if (!r.ok) throw new Error(r.error); R.toast('✔ Tersimpan'); segarkan(); })
        .catch(function (e) { R.toast('❌ ' + e.message); });
    };
    $('formPetugas').scrollIntoView({ behavior: 'smooth' });
  }
  function segarkan() { R.loadMaster().then(viewPetugas); }

  // ---------- tugas (Master_Tugas: tambah / ubah / hapus ruangan & pekerjaannya) ----------
  var MAX_TUGAS = 15;   // sama dengan MAX_TUGAS di Code.gs (kolom T1..T15 di sheet Harian)
  function daftarKategori() {
    var k = []; R.M.tugas.forEach(function (t) { if (k.indexOf(t.Kategori) < 0) k.push(t.Kategori); }); return k;
  }
  function viewTugas() {
    var h = '<button class="primary" id="btnTambahK">+ Tambah Ruangan</button><div class="card">';
    daftarKategori().forEach(function (k) {
      var n = R.M.tugas.filter(function (t) { return t.Kategori === k; }).length;
      h += '<div class="prow"><div><b>' + esc(k) + '</b><small>' + n + ' pekerjaan</small></div><div><button class="kecil" data-ek="' + esc(k) + '">Ubah</button></div></div>';
    });
    $('at-tugas').innerHTML = h + '</div><div id="formTugas"></div>';
    $('btnTambahK').onclick = function () { formTugas(null); };
    $('at-tugas').querySelectorAll('[data-ek]').forEach(function (b) { b.onclick = function () { formTugas(b.dataset.ek); }; });
  }
  function segarkanTugas() { return R.loadMaster().then(viewTugas); }

  function formTugas(kat) {
    var baru = !kat, namaBaru = '';
    var rows = baru ? [{ p: '', s: '', id: '' }] : R.M.tugas.filter(function (t) { return t.Kategori === kat; })
      .sort(function (a, b) { return a.No - b.No; }).map(function (t) { return { p: t.Pekerjaan, s: t.Standar, id: t.ID || '' }; });
    var box = $('formTugas');

    function gambar(fokusAkhir) {
      var h = '<div class="card form"><b>' + (baru ? 'Tambah Ruangan' : 'Ubah ' + esc(kat)) + '</b>' +
        (baru ? '<label>Nama ruangan<input id="tKat" placeholder="mis. GUDANG" value="' + esc(namaBaru) + '"></label>' : '') +
        '<b>Daftar pekerjaan <small style="font-weight:400">(maks ' + MAX_TUGAS + ')</small></b>';
      rows.forEach(function (r, i) {
        h += '<div class="trow"><span class="tno">' + (i + 1) + '</span><div class="tin">' +
          '<input data-p="' + i + '" value="' + esc(r.p) + '" placeholder="Pekerjaan">' +
          '<input data-s="' + i + '" value="' + esc(r.s) + '" placeholder="Standar (mis. Bersih, Tidak Kotor)"></div>' +
          '<div class="tbtn"><button type="button" data-up="' + i + '">↑</button><button type="button" data-dn="' + i + '">↓</button><button type="button" data-rm="' + i + '">✕</button></div></div>';
      });
      h += '<button type="button" class="ghost" id="tAdd"' + (rows.length >= MAX_TUGAS ? ' disabled' : '') + '>+ Tambah pekerjaan</button>' +
        '<button class="primary" id="tSimpan">Simpan</button>' +
        (baru ? '' : '<button type="button" class="ghost bahaya" id="tHapus">Hapus ruangan ini</button>') + '</div>';
      box.innerHTML = h;

      if (baru) $('tKat').oninput = function () { namaBaru = this.value; };
      box.querySelectorAll('[data-p]').forEach(function (e) { e.oninput = function () { rows[+e.dataset.p].p = e.value; }; });
      box.querySelectorAll('[data-s]').forEach(function (e) { e.oninput = function () { rows[+e.dataset.s].s = e.value; }; });
      box.querySelectorAll('[data-up]').forEach(function (b) { b.onclick = function () {
        var i = +b.dataset.up; if (i < 1) return; var x = rows[i]; rows[i] = rows[i - 1]; rows[i - 1] = x; gambar(); }; });
      box.querySelectorAll('[data-dn]').forEach(function (b) { b.onclick = function () {
        var i = +b.dataset.dn; if (i >= rows.length - 1) return; var x = rows[i]; rows[i] = rows[i + 1]; rows[i + 1] = x; gambar(); }; });
      box.querySelectorAll('[data-rm]').forEach(function (b) { b.onclick = function () { rows.splice(+b.dataset.rm, 1); gambar(); }; });
      $('tAdd').onclick = function () { rows.push({ p: '', s: '', id: '' }); gambar(true); };
      if (fokusAkhir) { var ins = box.querySelectorAll('[data-p]'); if (ins.length) ins[ins.length - 1].focus(); }

      $('tSimpan').onclick = function () {
        var nm = baru ? namaBaru.trim() : kat;
        var list = rows.filter(function (r) { return r.p.trim(); }).map(function (r) { return { Pekerjaan: r.p.trim(), Standar: r.s.trim(), ID: r.id }; });
        if (!nm) { R.toast('Nama ruangan wajib diisi'); return; }
        if (!list.length) { R.toast('Isi minimal 1 pekerjaan'); return; }
        post({ action: 'tugasSimpan', kategori: nm, baru: baru, tugas: list })
          .then(function (r) { if (!r.ok) throw new Error(r.error); R.toast('✔ Tersimpan'); return segarkanTugas(); })
          .catch(function (e) { R.toast('❌ ' + e.message); });
      };
      if (!baru) $('tHapus').onclick = function () {
        if (!confirm('Hapus ruangan ' + kat + '? Penugasan petugas di ruangan ini ikut lepas (data harian lama tetap tersimpan).')) return;
        post({ action: 'kategoriHapus', kategori: kat })
          .then(function (r) { if (!r.ok) throw new Error(r.error); R.toast('✔ Dihapus'); return segarkanTugas(); })
          .catch(function (e) { R.toast('❌ ' + e.message); });
      };
    }
    gambar();
    box.scrollIntoView({ behavior: 'smooth' });
  }

  // ---------- laporan kerusakan: tinjau, ubah status, tulis tindak lanjut ----------
  var STATUS = ['Baru', 'Diproses', 'Selesai'];
  function labelTabLaporan(n) {
    var b = document.querySelector('.admintabs [data-at="laporan"]');
    if (b) b.textContent = n > 0 ? 'Laporan (' + n + ')' : 'Laporan';
  }
  function hitungLaporan() {     // angka laporan yang belum selesai di tab admin
    R.apiGet({ action: 'laporan' }).then(function (r) {
      if (r.ok) labelTabLaporan((r.rows || []).filter(function (x) { return x.status !== 'Selesai'; }).length);
    }).catch(function () {});
  }
  function viewLaporan() {
    var box = $('at-laporan');
    box.innerHTML = '<div class="pesan">Memuat laporan...</div>';
    R.apiGet({ action: 'laporan' }).then(function (r) {
      if (!r.ok) throw new Error(r.error);
      var list = (r.rows || []).slice().sort(function (a, b) { return (a.status === 'Selesai' ? 1 : 0) - (b.status === 'Selesai' ? 1 : 0); });   // belum selesai di atas
      var buka = list.filter(function (x) { return x.status !== 'Selesai'; }).length;
      labelTabLaporan(buka);
      var h = '<div class="pesan"><b>' + buka + '</b> laporan belum selesai dari ' + list.length + ' laporan.</div>';
      if (!list.length) h = '<div class="pesan">Belum ada laporan kerusakan.</div>';
      list.forEach(function (x) {
        h += '<div class="lapadm" data-id="' + esc(x.id) + '">' + R.kartuLaporan(Object.assign({}, x, { tindak: '' })) +
          '<div class="card form"><label>Status<select data-st>' + STATUS.map(function (s) { return '<option' + (s === x.status ? ' selected' : '') + '>' + s + '</option>'; }).join('') + '</select></label>' +
          '<label>Tindak lanjut / catatan<textarea data-tl rows="2" maxlength="500" placeholder="mis. Sudah dihubungi teknisi, perbaikan Jumat">' + esc(x.tindak) + '</textarea></label>' +
          '<div class="baris"><button type="button" class="ghost bahaya" data-hapus>Hapus</button><button type="button" class="primary" data-simpan>Simpan</button></div></div></div>';
      });
      box.innerHTML = h;
      box.querySelectorAll('.lapadm').forEach(function (el) {
        var id = el.dataset.id;
        el.querySelector('[data-simpan]').onclick = function () {
          var btn = this; btn.disabled = true;
          post({ action: 'laporanStatus', id: id, status: el.querySelector('[data-st]').value, tindak: el.querySelector('[data-tl]').value })
            .then(function (r) { if (!r.ok) throw new Error(r.error); R.toast('✔ Tersimpan'); viewLaporan(); })
            .catch(function (e) { R.toast('❌ ' + e.message); btn.disabled = false; });
        };
        el.querySelector('[data-hapus]').onclick = function () {
          if (!confirm('Hapus laporan ini beserta fotonya? Tidak bisa dibatalkan.')) return;
          post({ action: 'laporanHapus', id: id })
            .then(function (r) { if (!r.ok) throw new Error(r.error); R.toast('✔ Dihapus'); viewLaporan(); })
            .catch(function (e) { R.toast('❌ ' + e.message); });
        };
      });
    }).catch(function (e) { box.innerHTML = '<div class="pesan">❌ ' + esc(e.message || 'Gagal memuat') + '</div>'; });
  }

  // ---------- pejabat penandatangan (Master_Pejabat; tampil di bagian TTD Excel) ----------
  function viewPejabat() {
    var h = '<div class="card form"><b>Pejabat penandatangan</b><small style="color:var(--muted)">Urutan = posisi kiri ke kanan di bagian tanda tangan Excel.</small>';
    var listPj = (R.M.pejabat || []).slice(0, 3);
    while (listPj.length < 3) listPj.push({ Peran: '', Nama: '', NIP: '', Instansi: '' });
    listPj.forEach(function (p, i) {
      h += '<div class="card form" data-pj="' + i + '"><b>Pejabat ' + (i + 1) + '</b>' +
        '<label>Jabatan / Peran<input data-f="Peran" value="' + esc(p.Peran) + '"></label>' +
        '<label>Nama<input data-f="Nama" value="' + esc(p.Nama) + '"></label>' +
        '<label>NIP<input data-f="NIP" value="' + esc(p.NIP) + '" placeholder="NIP. 1987..."></label>' +
        '<label>Instansi<input data-f="Instansi" value="' + esc(p.Instansi) + '"></label></div>';
    });
    $('at-pejabat').innerHTML = h + '<button class="primary" id="pjSimpan">Simpan</button></div>';
    $('pjSimpan').onclick = function () {
      var list = [].map.call($('at-pejabat').querySelectorAll('[data-pj]'), function (box) {
        var o = {}; box.querySelectorAll('[data-f]').forEach(function (e) { o[e.dataset.f] = e.value; }); return o;
      });
      $('pjSimpan').disabled = true;
      post({ action: 'pejabatSimpan', pejabat: list })
        .then(function (r) { if (!r.ok) throw new Error(r.error); R.toast('✔ Tersimpan'); return R.loadMaster().then(viewPejabat); })
        .catch(function (e) { R.toast('❌ ' + e.message); })
        .then(function () { var b = $('pjSimpan'); if (b) b.disabled = false; });
    };
  }

  // ---------- unduh (pilihan format Ringkas Log Harian, Ringkas Matriks, atau Detail Template) ----------
  var DESK_FORMAT = {
    log: '1 sheet per petugas berisi hanya tanggal, ruangan, dan daftar pekerjaan yang benar-benar dilaporkan (tanpa baris kosong), plus sheet RINGKASAN SEMUA.',
    matriks: '1 sheet per petugas (mengikuti kop & logo template.xlsx), merangkum semua ruangan ybs dalam 1 matriks tanggal 1–31, plus sheet RINGKASAN SEMUA.',
    detail: 'Format lengkap bawaan (template.xlsx) yang merinci setiap butir pekerjaan per ruangan dalam sheet terpisah.'
  };
  function viewUnduh() {
    $('at-unduh').innerHTML = '<div class="card form"><b>⬇ Unduh Rekap Bulanan (Excel / PDF)</b>' +
      '<label>Bulan <input type="month" id="uBulan"></label>' +
      '<label>Format Laporan <select id="uMode">' +
      '<option value="log">Ringkas — Log Harian (1 halaman/petugas)</option>' +
      '<option value="matriks">Ringkas — Matriks Ruangan (1 halaman/petugas)</option>' +
      '<option value="detail">Lengkap — Detail per Pekerjaan (Template)</option>' +
      '</select></label>' +
      '<small id="uDesc" style="color:var(--muted);line-height:1.45"></small>' +
      '<label>Petugas <select id="uPetugas"><option value="">Semua petugas</option>' +
      R.M.petugas.map(function (p) { return '<option>' + esc(p.Nama) + '</option>'; }).join('') + '</select></label>' +
      '<div class="unduhaksi"><button class="primary" id="uBtn">⬇ Unduh Excel</button><button type="button" class="btnpdf" id="uBtnPdf">📄 Unduh PDF</button></div>' +
      '<div id="uInfo" class="err"></div></div>';
    $('uBulan').value = R.hariIni().slice(0, 7);
    function updDesc() { $('uDesc').textContent = DESK_FORMAT[$('uMode').value] || ''; }
    $('uMode').onchange = updDesc;
    updDesc();
    function setSibuk(ya, teks) {
      $('uBtn').disabled = ya; $('uBtnPdf').disabled = ya;
      $('uInfo').style.color = ya ? 'var(--sub)' : '';
      $('uInfo').textContent = teks || '';
    }
    $('uBtn').onclick = function () {
      setSibuk(true, 'Menyusun file Excel...');
      R.buatExcel($('uBulan').value, $('uPetugas').value, $('uMode').value).then(function (f) {
        var a = document.createElement('a');
        var blobUrl = URL.createObjectURL(new Blob([f.buffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }));
        a.href = blobUrl;
        a.download = f.nama; document.body.appendChild(a); a.click(); a.remove();
        setTimeout(function () { URL.revokeObjectURL(blobUrl); }, 5000);
        setSibuk(false, '');
        R.toast('✔ Excel berhasil diunduh');
      }).catch(function (e) { setSibuk(false, '❌ ' + e.message); });
    };
    $('uBtnPdf').onclick = function () {
      setSibuk(true, 'Menyusun file PDF...');
      R.buatPdf($('uBulan').value, $('uPetugas').value, $('uMode').value).then(function () {
        setSibuk(false, '');
        R.toast('✔ PDF berhasil diunduh');
      }).catch(function (e) { setSibuk(false, '❌ ' + e.message); });
    };
  }

  // ---------- penyimpanan & auto-hapus foto lama + ubah password admin ----------
  function viewSimpan() {
    var box = $('at-simpan');
    box.innerHTML = '<div class="pesan">Memuat status penyimpanan...</div>';
    post({ action: 'retensiInfo' }).then(function (r) {
      if (!r.ok) throw new Error(r.error);
      var pilihan = [
        [30, '30 hari (1 bulan)'],
        [60, '60 hari (2 bulan) — disarankan'],
        [90, '90 hari (3 bulan)']
      ];
      if (!pilihan.some(function (x) { return x[0] === r.retensiHari; })) {
        pilihan.push([r.retensiHari, r.retensiHari + ' hari']);
      }
      var last = r.terakhir
        ? esc(R.fmtWaktu(r.terakhir.waktu)) + ' (' + ((r.terakhir.harianDihapus || 0) + (r.terakhir.laporanDihapus || 0) + (r.terakhir.orphanDihapus || 0)) + ' foto dibersihkan)'
        : 'Belum pernah berjalan';
      var modeTeks = r.hapusPermanen
        ? 'Hapus permanen langsung (Drive API aktif)'
        : 'Masuk Sampah Drive (otomatis hilang permanen setelah 30 hari)';

      box.innerHTML =
        '<div class="card form"><b>🗑 Hapus Foto Otomatis (Google Drive)</b>' +
        '<small style="color:var(--muted)">Foto bukti yang melewati batas masa simpan akan dihapus otomatis dari Google Drive. Data ceklis Excel dan teks riwayat laporan tetap aman. Foto laporan yang belum selesai tidak ikut dihapus.</small>' +
        '<div class="statgrid">' +
        '<div class="statbox ' + (r.triggerAktif ? 'ok' : 'warn') + '"><small>Jadwal 02:00 WIB</small><b>' + (r.triggerAktif ? '✔ Aktif' : '⚠ Nonaktif') + '</b></div>' +
        '<div class="statbox"><small>Foto Ceklis Harian</small><b>' + r.jumlahFotoHarian + ' foto</b></div>' +
        '<div class="statbox"><small>Foto Lapor Kerusakan</small><b>' + r.jumlahFotoLaporan + ' foto</b></div>' +
        '<div class="statbox ' + (r.fotoSiapHapus > 0 ? 'warn' : 'ok') + '"><small>Siap Dibersihkan</small><b>' + r.fotoSiapHapus + ' foto</b></div>' +
        '</div>' +
        '<div class="prow"><div><b>Mode penghapusan Drive</b><small>' + esc(modeTeks) + '</small></div></div>' +
        '<div class="prow"><div><b>Pembersihan terakhir</b><small>' + last + '</small></div></div>' +
        '<label>Masa simpan foto<select id="retHari">' +
        pilihan.map(function (p) { return '<option value="' + p[0] + '"' + (p[0] === r.retensiHari ? ' selected' : '') + '>' + esc(p[1]) + '</option>'; }).join('') +
        '</select></label>' +
        '<div class="baris"><button type="button" class="ghost" id="btnBersihNow">🧹 Bersihkan Sekarang</button><button type="button" class="primary" id="btnRetSimpan">Simpan Pengaturan</button></div>' +
        '<div id="retInfo" class="err"></div></div>' +
        '<div class="card form"><b>🔐 Ubah Password Admin</b>' +
        '<label>Password baru<input type="password" id="pinBaru1" placeholder="Minimal 4 karakter" autocomplete="new-password"></label>' +
        '<label>Ulangi password baru<input type="password" id="pinBaru2" placeholder="Ketik ulang password baru" autocomplete="new-password"></label>' +
        '<button type="button" class="primary" id="btnPinSimpan">Simpan Password</button>' +
        '<div id="pinInfo" class="err"></div></div>';

      $('btnRetSimpan').onclick = function () {
        var btn = this; btn.disabled = true;
        post({ action: 'retensiSimpan', retensiHari: +$('retHari').value })
          .then(function (res) { if (!res.ok) throw new Error(res.error); R.toast('✔ Pengaturan masa simpan tersimpan'); viewSimpan(); })
          .catch(function (e) { R.toast('❌ ' + e.message); btn.disabled = false; });
      };

      $('btnBersihNow').onclick = function () {
        if (!confirm('Hapus foto lama yang melewati batas ' + r.retensiHari + ' hari sekarang? Data ceklis harian tetap aman.')) return;
        var btn = this; btn.disabled = true;
        $('retInfo').style.color = '#51606f'; $('retInfo').textContent = 'Membersihkan foto lama...';
        post({ action: 'bersihkanFotoSekarang' })
          .then(function (res) {
            if (!res.ok) throw new Error(res.error);
            var x = res.hasil || {};
            var tot = (x.harianDihapus || 0) + (x.laporanDihapus || 0) + (x.orphanDihapus || 0);
            R.toast('✔ Selesai: ' + tot + ' foto dibersihkan');
            viewSimpan();
          })
          .catch(function (e) { $('retInfo').style.color = ''; $('retInfo').textContent = '❌ ' + e.message; btn.disabled = false; });
      };

      $('btnPinSimpan').onclick = function () {
        var p1 = $('pinBaru1').value.trim(), p2 = $('pinBaru2').value.trim();
        if (p1.length < 4) { $('pinInfo').textContent = 'Password minimal 4 karakter'; return; }
        if (p1 !== p2) { $('pinInfo').textContent = 'Konfirmasi password tidak cocok'; return; }
        var btn = this; btn.disabled = true; $('pinInfo').textContent = '';
        post({ action: 'ubahPinAdmin', pinBaru: p1 })
          .then(function (res) {
            if (!res.ok) throw new Error(res.error);
            pass = p1;
            R.toast('✔ Password admin berhasil diubah');
            $('pinBaru1').value = ''; $('pinBaru2').value = '';
          })
          .catch(function (e) { $('pinInfo').textContent = '❌ ' + e.message; })
          .then(function () { btn.disabled = false; });
      };
    }).catch(function (e) {
      box.innerHTML = '<div class="pesan">❌ ' + esc(e.message || 'Gagal memuat status penyimpanan') + '</div>';
    });
  }
})();
