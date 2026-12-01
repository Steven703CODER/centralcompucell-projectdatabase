(function () {
  'use strict';

  var katalogEl = document.getElementById('katalog');
  var katalog = [];
  try { katalog = katalogEl ? JSON.parse(katalogEl.textContent) : []; } catch (e) { katalog = []; }
  var byId = {};
  katalog.forEach(function (i) { byId[String(i.id)] = i; });

  function rupiah(n) { return 'Rp ' + Math.round(n).toLocaleString('id-ID'); }
  function angka(s) { var d = String(s).replace(/[^0-9]/g, ''); return d ? parseInt(d, 10) : 0; }

  function cari(q) {
    var kata = q.trim().toLowerCase().split(/\s+/).filter(Boolean);
    if (!kata.length) { return []; }
    var persis = q.trim().toLowerCase();
    var hasil = katalog.filter(function (i) {
      var teks = (i.nama + ' ' + i.merek + ' ' + i.kategori + ' ' + (i.kode || '')).toLowerCase();
      return kata.every(function (k) { return teks.indexOf(k) !== -1; });
    });
    /* kode yang cocok persis (misalnya hasil pindai barcode) selalu di urutan pertama */
    hasil.sort(function (a, b) {
      var x = (a.kode || '').toLowerCase() === persis ? 0 : 1;
      var y = (b.kode || '').toLowerCase() === persis ? 0 : 1;
      return x - y;
    });
    return hasil.slice(0, 8);
  }

  /* ---- isyarat saat barang ditambahkan: bunyi pendek, baris berkedip, teks status ---- */
  var bunyiCek = document.getElementById('bunyi');
  var statusTambah = document.getElementById('pesan-tambah');
  var audioCtx = null;
  if (bunyiCek) {
    try { if (window.localStorage.getItem('toko-bunyi') === '0') { bunyiCek.checked = false; } } catch (e) { /* abaikan */ }
    bunyiCek.addEventListener('change', function () {
      try { window.localStorage.setItem('toko-bunyi', bunyiCek.checked ? '1' : '0'); } catch (e) { /* abaikan */ }
    });
  }

  function bunyi() {
    if (!bunyiCek || !bunyiCek.checked) { return; }
    try {
      var AC = window.AudioContext || window.webkitAudioContext;
      if (!AC) { return; }
      audioCtx = audioCtx || new AC();
      if (audioCtx.state === 'suspended') { audioCtx.resume(); }
      var t = audioCtx.currentTime;
      var osc = audioCtx.createOscillator();
      var vol = audioCtx.createGain();
      osc.type = 'sine';
      osc.frequency.value = 880;
      vol.gain.setValueAtTime(0.0001, t);
      vol.gain.exponentialRampToValueAtTime(0.15, t + 0.01);
      vol.gain.exponentialRampToValueAtTime(0.0001, t + 0.14);
      osc.connect(vol);
      vol.connect(audioCtx.destination);
      osc.start(t);
      osc.stop(t + 0.16);
    } catch (e) { /* bunyi hanya pelengkap, abaikan jika gagal */ }
  }

  function beriIsyarat(tr, item, jumlah) {
    tr.classList.remove('baris-baru');
    void tr.offsetWidth; /* mulai ulang animasi bila barang yang sama ditambahkan lagi */
    tr.classList.add('baris-baru');
    if (statusTambah) {
      statusTambah.textContent = item.nama + ' ditambahkan' + (jumlah > 1 ? ', jumlah ' + jumlah : '') + '.';
    }
    bunyi();
  }

  /* ---- baris penjualan ---- */
  var tbody = document.getElementById('baris');
  var tpl = document.getElementById('baris-tpl');
  var totalEl = document.getElementById('total');
  var kosongEl = document.getElementById('baris-kosong');
  var pesanBaris = document.getElementById('pesan-baris');

  function hitung() {
    if (!tbody) { return; }
    var total = 0;
    var rows = tbody.querySelectorAll('tr');
    rows.forEach(function (tr) {
      var q = parseInt(tr.querySelector('.in-jumlah').value, 10) || 0;
      var h = angka(tr.querySelector('.in-harga').value);
      total += q * h;
      tr.querySelector('.baris-sub').textContent = rupiah(q * h);
    });
    if (totalEl) { totalEl.textContent = rupiah(total); }
    if (kosongEl) { kosongEl.hidden = rows.length > 0; }
    if (pesanBaris && rows.length > 0) { pesanBaris.hidden = true; }
  }

  function tambahBaris(item) {
    var ada = tbody.querySelector('tr[data-id="' + item.id + '"]');
    if (ada) {
      var q = ada.querySelector('.in-jumlah');
      q.value = (parseInt(q.value, 10) || 0) + 1;
      hitung();
      beriIsyarat(ada, item, parseInt(q.value, 10));
      return;
    }
    var tr = tpl.content.firstElementChild.cloneNode(true);
    tr.setAttribute('data-id', item.id);
    tr.querySelector('.in-id').value = item.id;
    tr.querySelector('.baris-nama').textContent = item.nama;
    tr.querySelector('.baris-merek').textContent = item.merek;
    tr.querySelector('.in-jumlah').value = 1;
    tr.querySelector('.in-harga').value = item.harga;
    tbody.appendChild(tr);
    hitung();
    beriIsyarat(tr, item, 1);
  }

  if (tbody && tpl) {
    tbody.addEventListener('input', hitung);
    tbody.addEventListener('click', function (e) {
      var b = e.target.closest('.hapus');
      if (b) { b.closest('tr').remove(); hitung(); }
    });
    hitung();
  }

  /* ---- pencarian barang ---- */
  function tampilkanPilihan(box, item) {
    var p = box.querySelector('.picker-pilihan');
    if (!p) { return; }
    p.textContent = item.nama + ', ' + item.merek + ' (' + rupiah(item.harga) + ')';
    p.hidden = false;
    var pesan = document.getElementById('pesan-barang');
    if (pesan) { pesan.hidden = true; }
  }

  document.querySelectorAll('.picker').forEach(function (box) {
    var input = box.querySelector('.picker-input');
    var hasil = box.querySelector('.picker-hasil');
    var mode = box.getAttribute('data-mode');
    var tampil = [];

    function tutup() { hasil.hidden = true; hasil.textContent = ''; tampil = []; }

    function pilih(item) {
      if (mode === 'baris') {
        tambahBaris(item);
      } else {
        box.querySelector('.picker-id').value = item.id;
        tampilkanPilihan(box, item);
      }
      input.value = '';
      tutup();
      input.focus();
    }

    function gambar() {
      var q = input.value;
      tampil = cari(q);
      hasil.textContent = '';
      if (!q.trim()) { hasil.hidden = true; return; }
      if (!tampil.length) {
        var kosong = document.createElement('p');
        kosong.className = 'picker-kosong';
        kosong.textContent = 'Barang tidak ditemukan. Periksa ejaan, atau tambahkan barang di menu Data barang.';
        hasil.appendChild(kosong);
        hasil.hidden = false;
        return;
      }
      tampil.forEach(function (item) {
        var b = document.createElement('button');
        b.type = 'button';
        b.className = 'picker-opsi';
        var n = document.createElement('span');
        n.className = 'picker-nama';
        n.textContent = item.nama;
        var m = document.createElement('span');
        m.className = 'picker-meta';
        m.textContent = item.merek + ', ' + item.kategori + ', ' + rupiah(item.harga) +
          (item.kode ? ', kode ' + item.kode : '') +
          (item.sisa !== null && item.sisa !== undefined ? ', stok ' + item.sisa : '');
        b.appendChild(n);
        b.appendChild(m);
        b.addEventListener('click', function () { pilih(item); });
        hasil.appendChild(b);
      });
      hasil.hidden = false;
    }

    input.addEventListener('input', gambar);
    input.addEventListener('keydown', function (e) {
      if (e.key === 'Enter') { e.preventDefault(); if (tampil.length) { pilih(tampil[0]); } }
      else if (e.key === 'Escape') { tutup(); }
    });
    document.addEventListener('click', function (e) { if (!box.contains(e.target)) { tutup(); } });

    if (mode === 'tunggal') {
      var sekarang = box.querySelector('.picker-id').value;
      if (sekarang && byId[sekarang]) { tampilkanPilihan(box, byId[sekarang]); }
    }
  });

  /* ---- jenis barang masuk atau keluar ---- */
  function aturJenis() {
    var dipilih = document.querySelector('input[name="jenis"]:checked');
    if (!dipilih) { return; }
    var keluar = dipilih.value === 'keluar';
    document.querySelectorAll('.untuk-masuk').forEach(function (el) { el.hidden = keluar; });
    document.querySelectorAll('.untuk-keluar').forEach(function (el) { el.hidden = !keluar; });
    var ket = document.getElementById('keterangan');
    if (ket) { ket.required = keluar; }
  }
  document.querySelectorAll('input[name="jenis"]').forEach(function (r) { r.addEventListener('change', aturJenis); });
  aturJenis();

  /* ---- cegah simpan ganda dan formulir kosong ---- */
  document.querySelectorAll('form[data-sekali]').forEach(function (form) {
    form.addEventListener('submit', function (e) {
      var masalah = false;
      if (tbody && tbody.querySelectorAll('tr').length === 0) {
        if (pesanBaris) { pesanBaris.hidden = false; }
        masalah = true;
      }
      var id = form.querySelector('.picker[data-mode="tunggal"] .picker-id');
      if (id && !id.value) {
        var pesan = document.getElementById('pesan-barang');
        if (pesan) { pesan.hidden = false; }
        masalah = true;
      }
      if (masalah) { e.preventDefault(); return; }
      setTimeout(function () {
        form.querySelectorAll('button[type="submit"]').forEach(function (b) { b.disabled = true; });
      }, 0);
    });
  });
  window.addEventListener('pageshow', function () {
    document.querySelectorAll('form[data-sekali] button[type="submit"]').forEach(function (b) { b.disabled = false; });
  });

  /* ---- konfirmasi sebelum tindakan yang tidak bisa diurungkan ---- */
  document.querySelectorAll('form[data-konfirmasi]').forEach(function (form) {
    form.addEventListener('submit', function (e) {
      if (!window.confirm(form.getAttribute('data-konfirmasi'))) { e.preventDefault(); }
    });
  });

  /* ---- cetak struk ---- */
  document.querySelectorAll('[data-cetak]').forEach(function (b) {
    b.addEventListener('click', function () { window.print(); });
  });

  /* ---- tombol lihat/tutup kata sandi (semua kolom kata sandi) ---- */
  document.querySelectorAll('input[type="password"]').forEach(function (input) {
    var bungkus = document.createElement('div');
    bungkus.className = 'sandi-bungkus';
    input.parentNode.insertBefore(bungkus, input);
    bungkus.appendChild(input);
    input.classList.add('sandi-input');

    var tombol = document.createElement('button');
    tombol.type = 'button';
    tombol.className = 'sandi-lihat';
    tombol.textContent = 'Lihat';
    tombol.setAttribute('aria-pressed', 'false');
    tombol.setAttribute('aria-label', 'Tampilkan kata sandi');
    tombol.addEventListener('click', function () {
      var tampak = input.type === 'password';
      input.type = tampak ? 'text' : 'password';
      tombol.textContent = tampak ? 'Tutup' : 'Lihat';
      tombol.setAttribute('aria-pressed', tampak ? 'true' : 'false');
      tombol.setAttribute('aria-label', tampak ? 'Sembunyikan kata sandi' : 'Tampilkan kata sandi');
      input.focus();
    });
    bungkus.appendChild(tombol);

    var capsInfo = document.createElement('p');
    capsInfo.className = 'petunjuk sandi-capslock';
    capsInfo.setAttribute('role', 'status');
    capsInfo.textContent = 'Caps Lock sedang aktif. Huruf yang diketik menjadi huruf besar.';
    capsInfo.hidden = true;
    bungkus.parentNode.insertBefore(capsInfo, bungkus.nextSibling);
    function cekCaps(e) {
      if (e.getModifierState) { capsInfo.hidden = !e.getModifierState('CapsLock'); }
    }
    input.addEventListener('keydown', cekCaps);
    input.addEventListener('keyup', cekCaps);
    input.addEventListener('blur', function () { capsInfo.hidden = true; });

    /* kolom kembali tertutup saat formulir dikirim, supaya tidak tersimpan sebagai teks biasa oleh browser */
    if (input.form) {
      input.form.addEventListener('submit', function () {
        input.type = 'password';
      });
    }
  });

  /* ---- barang tanpa merek: kolom merek dimatikan saat kotak centang aktif ---- */
  var tanpaMerek = document.getElementById('tanpa-merek');
  var merekInput = document.getElementById('merek');
  if (tanpaMerek && merekInput) {
    var sinkronMerek = function () {
      merekInput.disabled = tanpaMerek.checked;
      merekInput.required = !tanpaMerek.checked;
      if (tanpaMerek.checked) { merekInput.value = ''; }
    };
    tanpaMerek.addEventListener('change', sinkronMerek);
    sinkronMerek();
  }

  /* ---- tombol kembali ke atas untuk halaman yang panjang ---- */
  var keAtas = document.createElement('button');
  keAtas.type = 'button';
  keAtas.className = 'ke-atas tidak-cetak';
  keAtas.textContent = 'Ke atas';
  keAtas.setAttribute('aria-label', 'Kembali ke atas halaman');
  keAtas.hidden = true;
  document.body.appendChild(keAtas);
  var sedikitGerak = window.matchMedia && window.matchMedia('(prefers-reduced-motion: reduce)').matches;
  keAtas.addEventListener('click', function () {
    window.scrollTo({ top: 0, behavior: sedikitGerak ? 'auto' : 'smooth' });
  });
  window.addEventListener('scroll', function () {
    keAtas.hidden = window.scrollY < 600;
  }, { passive: true });
})();
