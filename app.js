/* Penghubung ke backend Apps Script (menggantikan google.script.run). */
(function () {
  'use strict';
  function call(fn, args) {
    var url = window.KEPEG_API || '';
    if (!/^https:\/\/script\.google\.com\/macros\/s\/[A-Za-z0-9_-]+\/exec$/.test(url) && !window.KEPEG_DEV) {
      return Promise.reject(new Error('Alamat backend belum diatur di config.js.'));
    }
    return fetch(url, { method: 'POST', redirect: 'follow', credentials: 'omit', cache: 'no-store',
      headers: { 'Content-Type': 'text/plain;charset=utf-8' }, body: JSON.stringify({ fn: fn, args: args }) })
      .then(function (r) { if (!r.ok) throw new Error('HTTP ' + r.status); return r.json(); });
  }
  window.google = { script: { get run() {
    var ok = null, fail = null;
    var p = new Proxy({}, { get: function (t, k) {
      if (k === 'withSuccessHandler') return function (f) { ok = f; return p; };
      if (k === 'withFailureHandler') return function (f) { fail = f; return p; };
      return function () { var a = Array.prototype.slice.call(arguments);
        call(k, a).then(function (res) { ok && ok(res); }).catch(function (e) { fail && fail(e); }); };
    } });
    return p;
  } } };
})();

(function () {
  'use strict';

  /* ================= STATE & HELPERS ================= */
  var S = { token: null, user: null, ticket: null, meta: null, filters: {}, charts: [], idleTimer: null, wb: null, file: null, parsed: null };
  var $ = function (id) { return document.getElementById(id); };
  var XLSX_URL = 'https://cdn.sheetjs.com/xlsx-0.20.3/package/dist/xlsx.full.min.js';
  var IDLE_MINUTES = 30;

  /** Buat elemen DOM dengan aman (semua teks lewat textContent — tidak ada innerHTML dari data). */
  function h(tag, attrs) {
    var el = document.createElement(tag);
    attrs = attrs || {};
    Object.keys(attrs).forEach(function (k) {
      var v = attrs[k];
      if (v == null || v === false) return;
      if (k === 'text') el.textContent = v;
      else if (k === 'class') el.className = v;
      else if (k.indexOf('on') === 0) el.addEventListener(k.slice(2), v);
      else el.setAttribute(k, v === true ? '' : v);
    });
    for (var i = 2; i < arguments.length; i++) append(el, arguments[i]);
    return el;
  }
  function append(el, c) {
    if (c == null || c === false) return;
    if (Array.isArray(c)) c.forEach(function (x) { append(el, x); });
    else if (typeof NodeList !== 'undefined' && c instanceof NodeList) Array.prototype.slice.call(c).forEach(function (x) { append(el, x); });
    else el.appendChild(typeof c === 'object' ? c : document.createTextNode(String(c)));
  }
  function clear(el) { while (el.firstChild) el.removeChild(el.firstChild); return el; }
  function fmt(n, d) { return n == null ? '—' : Number(n).toLocaleString('id-ID', { maximumFractionDigits: d == null ? 0 : d, minimumFractionDigits: d || 0 }); }
  function show(el, on) { el.classList.toggle('hidden', !on); }
  function msg(el, text, type) { el.textContent = text; el.className = 'msg' + (type ? ' ' + type : ''); show(el, !!text); }
  function toast(t) { var el = $('toast'); el.textContent = t; show(el, true); clearTimeout(toast._t); toast._t = setTimeout(function () { show(el, false); }, 3200); }
  function loading(on) { show($('loading'), on); }

  function api(fn) {
    var args = Array.prototype.slice.call(arguments, 1);
    return new Promise(function (resolve, reject) {
      google.script.run
        .withSuccessHandler(function (res) {
          if (res && res.ok) return resolve(res.data);
          if (res && res.auth) { endSession(res.error); return reject(new Error(res.error)); }
          reject(new Error((res && res.error) || 'Gagal memproses permintaan.'));
        })
        .withFailureHandler(function () { reject(new Error('Koneksi ke server gagal. Periksa jaringan lalu coba lagi.')); })[fn].apply(null, args);
    });
  }
  function withToken(fn) { var a = Array.prototype.slice.call(arguments, 1); return api.apply(null, [fn, S.token].concat(a)); }

  /* ================= AUTH ================= */
  $('frmLogin').addEventListener('submit', function (e) {
    e.preventDefault();
    msg($('authMsg'), '');
    loading(true);
    api('apiLogin', $('inUser').value, $('inPass').value).then(function (r) {
      $('inPass').value = '';
      if (r.otpRequired) {
        S.ticket = r.ticket; $('otpEmail').textContent = r.email;
        show($('frmLogin'), false); show($('frmOtp'), true); $('inOtp').value = ''; $('inOtp').focus();
      } else afterLogin(r);
    }).catch(function (err) { msg($('authMsg'), err.message, 'err'); }).finally(function () { loading(false); });
  });
  $('frmOtp').addEventListener('submit', function (e) {
    e.preventDefault();
    loading(true);
    api('apiVerifyOtp', S.ticket, $('inOtp').value).then(afterLogin)
      .catch(function (err) { msg($('authMsg'), err.message, 'err'); if (/masuk ulang/.test(err.message)) resetAuthForms(); })
      .finally(function () { loading(false); });
  });
  $('btnOtpBack').addEventListener('click', resetAuthForms);

  function resetAuthForms() {
    S.ticket = null;
    show($('frmLogin'), true); show($('frmOtp'), false); show($('frmForceChange'), false);
  }

  function afterLogin(r) {
    S.token = r.token; S.user = r.user; S.ticket = null;
    msg($('authMsg'), '');
    if (r.mustChange) { show($('frmLogin'), false); show($('frmOtp'), false); show($('frmForceChange'), true); $('fcOld').focus(); return; }
    enterApp();
  }

  $('frmForceChange').addEventListener('submit', function (e) {
    e.preventDefault();
    if ($('fcNew').value !== $('fcNew2').value) return msg($('authMsg'), 'Ulangan password baru tidak sama.', 'err');
    loading(true);
    withToken('apiChangePassword', $('fcOld').value, $('fcNew').value).then(function () {
      ['fcOld', 'fcNew', 'fcNew2'].forEach(function (id) { $(id).value = ''; });
      toast('Password berhasil diganti.');
      enterApp();
    }).catch(function (err) { msg($('authMsg'), err.message, 'err'); }).finally(function () { loading(false); });
  });

  $('btnLogout').addEventListener('click', function () {
    var t = S.token;
    endSession('Anda telah keluar.');
    if (t) api('apiLogout', t).catch(function () {});
  });

  /** Hapus semua data dari memori browser dan kembali ke layar login. */
  function endSession(reason) {
    S.token = null; S.user = null; S.meta = null; S.wb = null; S.parsed = null;
    destroyCharts();
    ['kpis', 'charts', 'lists', 'quality', 'tblList', 'tblUsers', 'tblAudit', 'tblImports', 'tblMap', 'printArea'].forEach(function (id) { clear($(id)); });
    S.lastDash = null; S.cards = []; S.peta = null; S.lay = null; S.tim = null; clear($('timList')); clear($('timKpis')); clear($('tblLay')); clear($('layKpis')); ['petaKpis', 'tblPeta', 'tblPetaOut', 'petaChartBox', 'petaKelasBox'].forEach(function (id) { clear($(id)); });
    show($('scrApp'), false); show($('scrLogin'), true); resetAuthForms();
    closeModal();
    if (reason) msg($('authMsg'), reason, '');
    clearTimeout(S.idleTimer);
  }

  function bumpIdle() {
    if (!S.token) return;
    clearTimeout(S.idleTimer);
    S.idleTimer = setTimeout(function () { var t = S.token; endSession('Sesi berakhir karena tidak ada aktivitas.'); if (t) api('apiLogout', t).catch(function () {}); }, IDLE_MINUTES * 60000);
  }
  ['click', 'keydown', 'mousemove', 'touchstart', 'scroll'].forEach(function (ev) { document.addEventListener(ev, bumpIdle, { passive: true }); });

  /* ================= APP SHELL ================= */
  function enterApp() {
    show($('scrLogin'), false); show($('scrApp'), true);
    $('tbUser').textContent = S.user.nama || S.user.username;
    $('tbRole').textContent = S.user.role;
    document.querySelectorAll('#tabs button').forEach(function (b) {
      var roles = b.getAttribute('data-roles');
      show(b, !roles || roles.split(',').indexOf(S.user.role) >= 0);
    });
    document.querySelectorAll('#laySub button').forEach(function (b) {
      var roles = b.getAttribute('data-roles');
      show(b, !roles || roles.split(',').indexOf(S.user.role) >= 0);
    });
    bumpIdle();
    openTab('dash');
    loadMeta().then(loadDashboard);
  }

  document.querySelectorAll('#tabs button').forEach(function (b) {
    b.addEventListener('click', function () { var t = b.getAttribute('data-tab'); openTab(t === 'layanan' ? (S.laySub || 'nominatif') : t); });
  });
  /** Menu di bawah Layanan Kepegawaian: Daftar Nominatif, Tugas Belajar, Impor Data, dan panel layanan. */
  var LAY_GROUP = { nominatif: 1, tubel: 1, 'import': 1, layanan: 1 };
  document.querySelectorAll('#laySub button').forEach(function (b) {
    b.addEventListener('click', function () {
      var g = b.getAttribute('data-go');
      if (g.indexOf('lay:') === 0) { S.layPanel = g.slice(4); document.querySelectorAll('#laySeg button').forEach(function (x) { x.classList.toggle('active', x.getAttribute('data-p') === S.layPanel); }); $('layCari').value = ''; openTab('layanan'); }
      else openTab(g);
    });
  });
  function openTab(name) {
    var inLay = !!LAY_GROUP[name];
    if (inLay && name !== 'import') S.laySub = name;
    document.querySelectorAll('#tabs button').forEach(function (b) { b.classList.toggle('active', b.getAttribute('data-tab') === (inLay ? 'layanan' : name)); });
    show($('laySub'), inLay);
    var cur = name === 'layanan' ? 'lay:' + S.layPanel : name;
    document.querySelectorAll('#laySub button').forEach(function (b) { b.classList.toggle('active', b.getAttribute('data-go') === cur); });
    document.querySelectorAll('.tab').forEach(function (t) { show(t, t.id === 'tab-' + name); });
    if (name === 'dash' && S.dashDirty && S.token) loadDashboard();
    if (name === 'peta') loadPeta();
    if (name === 'layanan') loadLayanan();
    if (name === 'tim') loadTim();
    if (name === 'beban') loadBeban();
    if (name === 'tubel') loadTubel();
    if (name === 'nominatif') loadNominatif();
    if (name === 'import') loadImports();
    if (name === 'users') loadUsers();
    if (name === 'audit') loadAudit();
    if (name === 'settings') loadConfig();
  }

  function loadMeta() {
    return withToken('apiGetMeta').then(function (m) {
      S.meta = m;
      $('tbSatker').textContent = m.satker || '';
      var fill = function (key) {
        var sel = document.querySelector('#filters select[data-f="' + key + '"]');
        if (!sel) return;
        var first = sel.options[0];
        clear(sel); sel.appendChild(first);
        (m.options[key] || []).forEach(function (v) {
          var label = key === 'ruang' ? (v === 'PPPK' ? 'PPPK' : 'Golongan ' + v) : v;
          sel.appendChild(h('option', { value: v, text: label }));
        });
        sel.value = S.filters[key] || '';
        if (key === 'kedudukan') show(sel, (m.options.kedudukan || []).length > 0);
      };
      ['eselon1', 'satker', 'unit', 'status', 'kedudukan', 'jenis_jabatan', 'ruang'].forEach(fill);
      fillJab();
      ['eselon1', 'satker'].forEach(function (k) { var sel = document.querySelector('#filters select[data-f="' + k + '"]'); show(sel, (m.options[k] || []).length > 1); });
    }).catch(function (err) { toast(err.message); });
  }

  /** Dropdown jabatan: dikelompokkan Fungsional / Pelaksana, nilai = "Jenis::Nama jabatan". */
  /** Dropdown bertingkat: muncul setelah jenis jabatan Fungsional/Pelaksana dipilih.
   *  Fungsional: dikelompokkan per rumpun (opsi "semua jenjang" + tiap jenjang). Pelaksana: daftar nama jabatan. */
  function fillJab() {
    var sel = document.querySelector('#filters select[data-f="jab"]');
    var tree = (S.meta && S.meta.options && S.meta.options.jabTree) || {};
    var jenis = S.filters.jenis_jabatan || '';
    clear(sel);
    if (jenis === 'Fungsional') {
      sel.appendChild(h('option', { value: '', text: 'Semua jabatan fungsional' }));
      (tree.Fungsional || []).forEach(function (g) {
        var og = h('optgroup', { label: g.rumpun });
        if (g.items.length > 1) og.appendChild(h('option', { value: 'R::' + g.rumpun, text: g.rumpun + ' — semua jenjang' }));
        g.items.forEach(function (n) { og.appendChild(h('option', { value: 'J::' + n, text: n })); });
        sel.appendChild(og);
      });
    } else if (jenis === 'Pelaksana') {
      sel.appendChild(h('option', { value: '', text: 'Semua jabatan pelaksana' }));
      (tree.Pelaksana || []).forEach(function (n) { sel.appendChild(h('option', { value: 'J::' + n, text: n })); });
    }
    var has = sel.options.length > 1;
    if (!has || !Array.prototype.some.call(sel.options, function (o) { return o.value === S.filters.jab; })) S.filters.jab = '';
    sel.value = S.filters.jab || '';
    show(sel, has);
  }

  document.querySelectorAll('#filters select').forEach(function (sel) {
    sel.addEventListener('change', function () {
      var key = sel.getAttribute('data-f');
      S.filters[key] = sel.value;
      if (key === 'jenis_jabatan') { S.filters.jab = ''; fillJab(); }
      S.listPage = 0;
      loadDashboard();
    });
  });
  $('btnReset').addEventListener('click', function () {
    S.filters = {}; document.querySelectorAll('#filters select').forEach(function (s) { s.value = ''; }); fillJab(); $('qList').value = ''; S.listPage = 0; loadDashboard();
  });

  /* ================= DASHBOARD ================= */
  function destroyCharts() { S.charts.forEach(function (c) { try { c.destroy(); } catch (e) {} }); S.charts = []; }

  function loadDashboard() {
    if (!S.token) return;
    if ($('tab-dash').classList.contains('hidden')) { S.dashDirty = true; return; }
    S.dashDirty = false;
    loading(true);
    withToken('apiGetDashboard', S.filters).then(renderDashboard).catch(function (err) { toast(err.message); }).finally(function () { loading(false); });
  }

  function renderDashboard(d) {
    destroyCharts();
    S.lastDash = d;
    var empty = $('dashEmpty'), body = $('dashBody');
    var lastImp = S.meta && S.meta.lastImport;
    $('asOf').textContent = (d.asOf ? 'Dihitung per ' + d.asOf : '') + (lastImp ? ' · Data impor terakhir ' + lastImp.waktu + ' (' + fmt(lastImp.jumlah) + ' baris)' : '');
    if (d.suppressed) {
      empty.textContent = 'Kelompok yang dipilih berisi kurang dari ' + d.minN + ' orang. Untuk menjaga kerahasiaan, angkanya tidak ditampilkan. Silakan perluas filter.';
      show(empty, true); show(body, false); return;
    }
    if (!d.n) { S.listRows = []; 
      empty.textContent = S.meta && S.meta.total ? 'Tidak ada pegawai yang sesuai filter.' : 'Belum ada data pegawai.' + (S.user.role === 'ADMIN' ? ' Silakan impor file Excel melalui menu Layanan Kepegawaian › Impor Data.' : ' Hubungi admin untuk mengimpor data.');
      show(empty, true); show(body, false); return;
    }
    show(empty, false); show(body, true);
    renderKpis(d);
    renderCharts(d);
    renderLists(d);
    renderQuality(d);
    loadList();
  }

  function renderKpis(d) {
    var k = d.kpi, el = clear($('kpis'));
    var subStatus = ['PNS ' + fmt(k.pns - k.cpns), k.cpns ? 'CPNS ' + fmt(k.cpns) : null, 'PPPK ' + fmt(k.pppk), k.nonAsn ? 'Non-ASN ' + fmt(k.nonAsn) : null].filter(Boolean).join(' · ');
    var tile = function (label, val, sub, cls) {
      return h('div', { class: 'kpi' }, h('div', { class: 'k-label', text: label }), h('div', { class: 'k-val', text: val }), h('div', { class: 'k-sub ' + (cls || ''), text: sub || '' }));
    };
    append(el, [
      tile('Jumlah pegawai', fmt(k.total), subStatus),
      tile('Laki-laki / Perempuan', fmt(k.laki) + ' / ' + fmt(k.perempuan), k.total ? Math.round(k.laki / k.total * 100) + '% / ' + Math.round(k.perempuan / k.total * 100) + '%' : ''),
      tile('Rata-rata usia', k.rataUsia == null ? '—' : fmt(k.rataUsia, 1) + ' th', d.available.tgl_lahir ? 'dari tanggal lahir / NIP' : 'data tanggal lahir tidak tersedia'),
      tile('Rata-rata masa kerja', k.rataMasaKerja == null ? '—' : fmt(k.rataMasaKerja, 1) + ' th', d.available.tmt_cpns ? 'sejak TMT CPNS' : 'data TMT CPNS tidak tersedia'),
      tile('Pensiun ≤ 12 bulan', fmt(k.pensiun12), k.lewatBup ? '⚠ ' + fmt(k.lewatBup) + ' pegawai sudah melewati BUP — cek data' : (k.pensiun12 ? '⚠ Perlu perencanaan pengganti' : 'Tidak ada'), k.pensiun12 || k.lewatBup ? 'status-warn' : ''),
      tile('Proyeksi KP ' + k.periodeKp, d.available.tmt_gol ? fmt(k.kpBerikut) : '—', d.available.tmt_gol ? 'KP reguler, indikatif' : 'butuh kolom TMT Golongan')
    ]);
  }

  // Palet grafik tervalidasi (kontras ≥ 3:1, aman buta warna): biru OSDM + oranye tua
  var COLORS = { s1: '#0069F6', s2: '#E8730C', muted: '#C9CDD4', grid: '#EDEDED', tick: '#2f2f2f', label: '#0F0F0F' };
  var FONT = "'Inter', system-ui, sans-serif";
  /** Label angka di ujung setiap batang agar grafik terbaca tanpa harus mengarahkan kursor. */
  var VALUE_LABELS = {
    id: 'valueLabels',
    afterDatasetsDraw: function (chart, args, opt) {
      if (opt === false || (opt && opt.display === false)) return;
      var ctx = chart.ctx, horiz = chart.options.indexAxis === 'y', stacked = chart.options.scales && chart.options.scales.x && chart.options.scales.x.stacked;
      ctx.save(); ctx.font = '600 11.5px ' + FONT; ctx.fillStyle = COLORS.label;
      chart.data.datasets.forEach(function (ds, di) {
        var meta = chart.getDatasetMeta(di); if (meta.hidden) return;
        meta.data.forEach(function (el, i) {
          var v = Math.abs(Number(ds.data[i]) || 0); if (!v) return;
          var txt = Number(v).toLocaleString('id-ID');
          if (horiz) {
            var neg = Number(ds.data[i]) < 0;
            ctx.textBaseline = 'middle'; ctx.textAlign = neg ? 'right' : 'left';
            ctx.fillText(txt, el.x + (neg ? -5 : 5), el.y);
          } else {
            if (Math.abs(el.base - el.y) < 1 && !stacked) return;
            ctx.textBaseline = 'bottom'; ctx.textAlign = 'center';
            ctx.fillText(txt, el.x, el.y - 3);
          }
        });
      });
      ctx.restore();
    }
  };

  function card(title, sub, items, opts) {
    opts = opts || {};
    var box = h('div', { class: 'chart-box' });
    var tbl = h('div', { class: 'hidden' });
    var toggle = h('button', { class: 'toggle', type: 'button', text: 'Tabel', onclick: function () {
      var showTbl = tbl.classList.contains('hidden');
      show(tbl, showTbl); show(box, !showTbl); toggle.textContent = showTbl ? 'Grafik' : 'Tabel';
    } });
    var c = h('div', { class: 'chart-card' + (opts.wide ? ' wide' : '') },
      h('div', { class: 'chart-h' }, h('div', {}, h('h4', { text: title }), sub ? h('div', { class: 'sub', text: sub }) : null), opts.na ? null : toggle),
      opts.legend || null, opts.na ? h('div', { class: 'na', text: opts.na }) : [box, tbl]);
    if (!opts.na && items) {
      var cols = opts.tableCols || [['Kategori', 'label'], ['Jumlah', 'value']];
      append(tbl, h('table', { class: 'mini-tbl' },
        h('thead', {}, h('tr', {}, cols.map(function (cc, i) { return h('th', { class: i ? 'num' : '', text: cc[0] }); }))),
        h('tbody', {}, items.map(function (it) { return h('tr', {}, cols.map(function (cc, i) { return h('td', { class: i ? 'num' : '', text: i ? fmt(it[cc[1]]) : it[cc[1]] }); })); }))));
    }
    if (opts.height) box.style.height = opts.height + 'px';
    $('charts').appendChild(c);
    (S.cards = S.cards || []).push({ title: title, sub: sub, items: items, cols: opts.tableCols || [['Kategori', 'label'], ['Jumlah', 'value']], na: opts.na, box: box, wide: !!opts.wide });
    return box;
  }

  function baseOpts(horizontal) {
    var valAxis = { beginAtZero: true, grace: '12%', grid: { color: COLORS.grid }, border: { display: false }, ticks: { color: '#6b6b6b', precision: 0, font: { family: FONT, size: 11.5 } } };
    var catAxis = { grid: { display: false }, border: { color: '#bdbdbd' }, ticks: { color: COLORS.tick, font: { family: FONT, size: 12, weight: '500' }, autoSkip: false } };
    if (!horizontal) { // label sumbu datar tidak dimiringkan: label panjang dipecah dua baris
      catAxis.ticks.maxRotation = 0; catAxis.ticks.minRotation = 0;
      catAxis.ticks.callback = function (v) { var l = String(this.getLabelForValue(v)); var i = l.lastIndexOf(' '); return l.length >= 6 && i > 0 ? [l.slice(0, i), l.slice(i + 1)] : l; };
    }
    return {
      responsive: true, maintainAspectRatio: false, animation: { duration: 250 },
      indexAxis: horizontal ? 'y' : 'x',
      interaction: { mode: 'nearest', intersect: false, axis: horizontal ? 'y' : 'x' },
      layout: { padding: horizontal ? { right: 28 } : { top: 18 } },
      plugins: { legend: { display: false }, tooltip: { backgroundColor: '#0F0F0F', titleFont: { family: FONT }, bodyFont: { family: FONT }, padding: 10, displayColors: false,
        callbacks: { label: function (ctx) { return fmt(Math.abs(ctx.parsed[horizontal ? 'x' : 'y'])) + ' pegawai'; } } } },
      scales: horizontal ? { x: valAxis, y: catAxis } : { x: catAxis, y: valAxis }
    };
  }

  function bar(box, items, opts) {
    opts = opts || {};
    var canvas = h('canvas', { role: 'img', 'aria-label': opts.aria || 'Grafik batang' });
    if (opts.horizontal && !box.style.height) box.style.height = Math.max(200, items.length * 30 + 50) + 'px'; // ruang cukup untuk setiap label
    box.appendChild(canvas);
    var o = baseOpts(opts.horizontal);
    if (opts.horizontal) o.scales.y.ticks.callback = function (v) { var l = this.getLabelForValue(v); return l.length > 34 ? l.slice(0, 33) + '…' : l; };
    var ch = new Chart(canvas, {
      type: 'bar',
      data: { labels: items.map(function (i) { return i.label; }), datasets: [{ data: items.map(function (i) { return i.value; }), backgroundColor: opts.color || COLORS.s1, borderRadius: 4, borderSkipped: 'start', maxBarThickness: 34, categoryPercentage: .8, barPercentage: .9 }] },
      options: o, plugins: [VALUE_LABELS]
    });
    S.charts.push(ch);
  }

  function renderCharts(d) {
    clear($('charts'));
    S.cards = [];
    var c = d.charts, av = d.available;
    var gol = c.golongan.filter(function (x) { return x.label !== 'Tidak diketahui'; });
    bar(card('Sebaran golongan', 'PNS/CPNS (I/a–IV/e) dan PPPK', c.golongan, { wide: gol.length > 12 }), c.golongan, { aria: 'Sebaran golongan' });
    bar(card('Jenis pegawai', null, c.status), c.status, { horizontal: true });

    // Piramida usia
    var legend = h('div', { class: 'legend' }, h('span', {}, h('i', { style: 'background:' + COLORS.s1 }), 'Laki-laki'), h('span', {}, h('i', { style: 'background:' + COLORS.s2 }), 'Perempuan'));
    var pyrItems = c.piramida.map(function (p) { return { label: p.label, L: p.L, P: p.P }; });
    var pyrBox = card('Piramida usia', c.usiaUnknown ? c.usiaUnknown + ' pegawai tanpa data usia' : 'Kelompok usia menurut jenis kelamin', pyrItems,
      { legend: legend, tableCols: [['Usia', 'label'], ['Laki-laki', 'L'], ['Perempuan', 'P']], na: av.tgl_lahir ? null : 'Tanggal lahir tidak tersedia (kolom tanggal lahir / NIP 18 digit tidak ditemukan).' });
    if (av.tgl_lahir) {
      var cv = h('canvas', { role: 'img', 'aria-label': 'Piramida usia' }); pyrBox.appendChild(cv);
      var o = baseOpts(true);
      o.scales.x.stacked = true; o.scales.y.stacked = true; o.scales.y.reverse = true; o.layout = { padding: { left: 26, right: 26 } };
      o.scales.x.ticks.callback = function (v) { return Math.abs(v); };
      o.plugins.tooltip.displayColors = true;
      o.plugins.tooltip.callbacks.label = function (ctx) { return ctx.dataset.label + ': ' + fmt(Math.abs(ctx.parsed.x)); };
      S.charts.push(new Chart(cv, { type: 'bar', options: o, data: { labels: pyrItems.map(function (p) { return p.label; }), datasets: [
        { label: 'Laki-laki', data: pyrItems.map(function (p) { return -p.L; }), backgroundColor: COLORS.s1, borderRadius: 4, borderSkipped: 'end', maxBarThickness: 22 },
        { label: 'Perempuan', data: pyrItems.map(function (p) { return p.P; }), backgroundColor: COLORS.s2, borderRadius: 4, borderSkipped: 'start', maxBarThickness: 22 }] }, plugins: [VALUE_LABELS] }));
    }

    var mkBox = card('Masa kerja', c.masaKerjaUnknown ? c.masaKerjaUnknown + ' pegawai tanpa TMT CPNS' : 'Sejak TMT CPNS / pengangkatan', c.masaKerja, { na: av.tmt_cpns ? null : 'TMT CPNS tidak tersedia.' });
    if (av.tmt_cpns) bar(mkBox, c.masaKerja);

    bar(card('Jenis jabatan', null, c.jenisJabatan), c.jenisJabatan, { horizontal: true });

    var pendBox = card('Pendidikan terakhir', null, c.pendidikan, { na: av.pendidikan ? null : 'Kolom pendidikan tidak ada di file yang diimpor. Tambahkan kolom "Pendidikan Terakhir" saat ekspor agar grafik ini tampil.' });
    if (av.pendidikan) bar(pendBox, c.pendidikan);

    if (av.kedudukan) bar(card('Kedudukan', null, c.kedudukan), c.kedudukan, { horizontal: true });
    if (c.jabFungsional && c.jabFungsional.length) bar(card('Jabatan fungsional', 'Per nama jabatan, semua jenjang' + (c.jabFungsional.length >= 20 ? ' · 19 terbanyak + lainnya' : ''), c.jabFungsional,
      { wide: true, height: Math.max(200, c.jabFungsional.length * 26 + 40) }), c.jabFungsional, { horizontal: true });
    if (c.jenjang && c.jenjang.length) bar(card('Jenjang jabatan fungsional', null, c.jenjang), c.jenjang);
    if (c.jabPelaksana && c.jabPelaksana.length) bar(card('Jabatan pelaksana', 'Per nama jabatan' + (c.jabPelaksana.length >= 20 ? ' · 19 terbanyak + lainnya' : ''), c.jabPelaksana,
      { wide: true, height: Math.max(200, c.jabPelaksana.length * 26 + 40) }), c.jabPelaksana, { horizontal: true });
    if (av.kelas_jabatan) bar(card('Kelas jabatan', null, c.kelasJabatan, { height: Math.max(220, c.kelasJabatan.length * 26 + 40) }), c.kelasJabatan, { horizontal: true });
    if (av.tmt_jabatan) bar(card('Lama menduduki jabatan', 'Sejak TMT jabatan', c.lamaJabatan), c.lamaJabatan);

    var penBox = card('Proyeksi pensiun per tahun', 'Indikatif, berdasarkan BUP', c.pensiunPerTahun, { na: av.tgl_lahir ? null : 'Butuh data tanggal lahir.' });
    if (av.tgl_lahir) bar(penBox, c.pensiunPerTahun, { color: COLORS.s2 });

    if (av.satker && c.satker.length > 1) bar(card('Satker', null, c.satker, { wide: true, height: Math.max(220, c.satker.length * 28 + 40) }), c.satker, { horizontal: true });
    bar(card('Unit organisasi', /^Lainnya/.test((c.unit[c.unit.length - 1] || {}).label || '') ? '24 unit terbesar + lainnya' : null, c.unit, { wide: true, height: Math.max(220, c.unit.length * 28 + 40) }), c.unit, { horizontal: true });

    if (d.trend && d.trend.length >= 2) {
      var tBox = card('Tren jumlah pegawai', 'Per impor data (seluruh satker, tanpa filter)', d.trend.map(function (t) { return { label: t.waktu, value: t.jumlah }; }), { wide: true });
      var tc = h('canvas', { role: 'img', 'aria-label': 'Tren jumlah pegawai' }); tBox.appendChild(tc);
      var to = baseOpts(false); to.scales.y.beginAtZero = false; to.interaction = { mode: 'index', intersect: false };
      S.charts.push(new Chart(tc, { type: 'line', options: to, data: { labels: d.trend.map(function (t) { return t.waktu; }),
        datasets: [{ data: d.trend.map(function (t) { return t.jumlah; }), borderColor: COLORS.s1, backgroundColor: COLORS.s1, borderWidth: 2, pointRadius: 4, pointHoverRadius: 6, tension: 0 }] }, plugins: [VALUE_LABELS] }));
    }
  }

  function dataTable(cols, rows) {
    return h('table', { class: 'tbl' },
      h('thead', {}, h('tr', {}, cols.map(function (c) { return h('th', { class: c[2] ? 'num' : '', text: c[0] }); }))),
      h('tbody', {}, rows.length ? rows.map(function (r) { return h('tr', {}, cols.map(function (c) { return h('td', { class: c[2] ? 'num' : '', text: r[c[1]] == null ? '' : r[c[1]] }); })); })
        : h('tr', {}, h('td', { colspan: cols.length, class: 'muted', text: 'Tidak ada data.' }))));
  }

  function renderLists(d) {
    var el = clear($('lists'));
    if (!d.lists) return;
    if (d.available.tgl_lahir) {
      append(el, h('div', { class: 'card' }, h('h3', { text: 'Pegawai yang pensiun dalam 24 bulan (' + d.lists.pensiun.length + ')' }),
        h('p', { class: 'hint', text: 'TMT pensiun = tanggal 1 bulan berikutnya setelah mencapai BUP. Tanda "(lewat)" berarti tanggalnya sudah terlewati: periksa apakah data perlu diperbarui. Indikatif; verifikasi dengan SK.' }),
        h('div', { class: 'tbl-wrap' }, dataTable([['TMT Pensiun', 'tmt'], ['Nama', 'nama'], ['NIP', 'nip'], ['Gol.', 'golongan'], ['Jabatan', 'jabatan'], ['Unit', 'unit_kerja'], ['BUP', 'bup', 1]], d.lists.pensiun))));
    }
    if (d.available.tmt_gol) {
      append(el, h('div', { class: 'card' }, h('h3', { text: 'Proyeksi kenaikan pangkat reguler periode ' + d.kpi.periodeKp + ' (' + d.lists.kp.length + ')' }),
        h('p', { class: 'hint', text: 'Pegawai PNS dengan masa dalam golongan ≥ 4 tahun pada periode tersebut. Belum memperhitungkan ijazah, SKP, atau batas golongan jabatan.' }),
        h('div', { class: 'tbl-wrap' }, dataTable([['Nama', 'nama'], ['NIP', 'nip'], ['Gol.', 'golongan'], ['Naik ke', 'naikKe'], ['TMT Gol.', 'tmt_gol'], ['Jabatan', 'jabatan'], ['Unit', 'unit_kerja']], d.lists.kp))));
    }
  }

  function renderQuality(d) {
    var q = d.quality, parts = Object.keys(q).filter(function (k) { return q[k] && q[k] < d.n; }).map(function (k) { return fmt(q[k]) + ' tanpa ' + k; });
    $('quality').textContent = parts.length ? 'Kelengkapan data (dalam filter ini): ' + parts.join(' · ') + '.' : '';
  }

  /* ================= CETAK LAPORAN (PDF / WORD) =================
   * Laporan disusun di browser dari data yang sudah tampil di dashboard.
   * Tidak ada file laporan yang disimpan di server; setiap cetak dicatat di log audit. */
  var DOCX_URL = 'https://cdn.jsdelivr.net/npm/docx@8.5.0/build/index.umd.js';
  var DOCX_SRI = 'sha384-4xaIisuLEy2lo2HkB2C4rEf7v8jbTb2kuogX6TkuEt9feTWKBSFSOzsqNNbV+sKh';

  $('btnRepPdf').addEventListener('click', function () { reportDialog('pdf'); });
  $('btnRepDocx').addEventListener('click', function () { reportDialog('docx'); });

  function reportDialog(format) {
    var d = S.lastDash;
    if (!d || !d.n || d.suppressed) return toast('Tidak ada data dashboard untuk dicetak.');
    var canNames = S.user.role !== 'PIMPINAN' && d.lists;
    var cbCharts = h('input', { type: 'checkbox', checked: true });
    var cbNames = h('input', { type: 'checkbox' });
    openModal([h('h3', { text: 'Cetak laporan — ' + (format === 'pdf' ? 'PDF' : 'Word (.docx)') }),
      h('p', { class: 'hint', text: 'Laporan mengikuti filter yang sedang aktif: ' + filterText() + '.' }),
      h('label', { class: 'check' }, cbCharts, 'Sertakan grafik'),
      canNames ? h('label', { class: 'check' }, cbNames, 'Sertakan daftar nama (pegawai sesuai filter, pensiun & proyeksi KP)') : null,
      canNames ? h('p', { class: 'hint', text: 'Daftar nama bersifat rahasia. Sertakan hanya bila diperlukan; NIP mengikuti aturan penyamaran peran Anda.' }) : null,
      format === 'pdf' ? h('p', { class: 'hint', text: 'Jendela cetak akan terbuka. Pilih printer, atau "Simpan sebagai PDF" untuk menyimpan file.' }) : null,
      h('div', { class: 'row end' }, h('button', { class: 'btn ghost', text: 'Batal', onclick: closeModal }),
        h('button', { class: 'btn primary', text: format === 'pdf' ? 'Cetak / simpan PDF' : 'Unduh Word', onclick: function () {
          var opt = { charts: cbCharts.checked, names: !!(canNames && cbNames.checked) };
          closeModal(); makeReport(format, opt);
        } }))]);
  }

  function filterText() {
    var parts = [];
    document.querySelectorAll('#filters select').forEach(function (sel) {
      if (sel.value) parts.push(sel.options[sel.selectedIndex].text);
    });
    return parts.length ? parts.join(', ') : 'tanpa filter (seluruh pegawai)';
  }

  function chartImage(box) {
    var ch = S.charts.filter(function (c) { return c.canvas && c.canvas.parentNode === box; })[0];
    if (!ch) return null;
    var src = ch.canvas, w = src.width, hgt = src.height;
    var cv = document.createElement('canvas'); cv.width = w; cv.height = hgt;
    var ctx = cv.getContext('2d'); ctx.fillStyle = '#ffffff'; ctx.fillRect(0, 0, w, hgt); ctx.drawImage(src, 0, 0);
    return { url: cv.toDataURL('image/png'), w: w, h: hgt };
  }

  function pad(n) { return ('0' + n).slice(-2); }
  function nowText() { var d = new Date(); return d.getDate() + '/' + pad(d.getMonth() + 1) + '/' + d.getFullYear() + ' ' + pad(d.getHours()) + ':' + pad(d.getMinutes()); }

  function buildModel(opt) {
    var d = S.lastDash, k = d.kpi;
    var m = {
      title: 'Laporan Kepegawaian', satker: (S.meta && S.meta.satker) || '', asOf: d.asOf, filter: filterText(),
      by: (S.user.nama || S.user.username) + ' (' + S.user.role + ')', at: nowText(),
      kpis: [
        ['Jumlah pegawai', fmt(k.total), ['PNS ' + fmt(k.pns - k.cpns), k.cpns ? 'CPNS ' + fmt(k.cpns) : '', 'PPPK ' + fmt(k.pppk), k.nonAsn ? 'Non-ASN ' + fmt(k.nonAsn) : ''].filter(Boolean).join(' · ')],
        ['Laki-laki / Perempuan', fmt(k.laki) + ' / ' + fmt(k.perempuan), k.total ? Math.round(k.laki / k.total * 100) + '% / ' + Math.round(k.perempuan / k.total * 100) + '%' : ''],
        ['Rata-rata usia', k.rataUsia == null ? '—' : fmt(k.rataUsia, 1) + ' th', ''],
        ['Rata-rata masa kerja', k.rataMasaKerja == null ? '—' : fmt(k.rataMasaKerja, 1) + ' th', 'sejak TMT CPNS'],
        ['Pensiun ≤ 12 bulan', fmt(k.pensiun12), k.lewatBup ? fmt(k.lewatBup) + ' sudah melewati BUP' : ''],
        ['Proyeksi KP ' + k.periodeKp, d.available.tmt_gol ? fmt(k.kpBerikut) : '—', d.available.tmt_gol ? 'indikatif' : 'data TMT golongan tidak ada']
      ],
      sections: [], lists: [], quality: $('quality').textContent
    };
    (S.cards || []).forEach(function (c) {
      if (c.na) { m.sections.push({ title: c.title, sub: c.sub, na: c.na }); return; }
      var cols = c.cols.map(function (x, i) { return { label: x[0], key: x[1], num: i > 0 }; });
      var rows = (c.items || []).map(function (it) { return cols.map(function (cc) { return cc.num ? fmt(it[cc.key]) : String(it[cc.key]); }); });
      m.sections.push({ title: c.title, sub: c.sub, img: opt.charts ? chartImage(c.box) : null, cols: cols, rows: rows, wide: c.wide });
    });
    if (opt.names && S.listRows && S.listRows.length) {
      m.lists.push({ title: 'Daftar pegawai sesuai filter (' + fmt(S.listRows.length) + ')', note: 'Filter: ' + filterText() + (S.listMasked ? ' · NIP disamarkan sesuai peran pencetak.' : ''),
        cols: [['No', 'no'], ['Nama', 'nama'], ['NIP', 'nip'], ['Gol.', 'golongan'], ['Jabatan', 'jabatan'], ['Pendidikan', 'pendidikan'], ['Unit', 'unit_kerja'], ['Usia', 'usia']],
        rows: S.listRows.map(function (r, i) { var o = Object.assign({}, r); o.no = i + 1; return o; }) });
    }
    if (opt.names && d.lists) {
      var L = d.lists;
      if (d.available.tgl_lahir) m.lists.push({ title: 'Pegawai yang pensiun dalam 24 bulan (' + L.pensiun.length + ')', note: 'TMT pensiun = tanggal 1 bulan berikutnya setelah mencapai BUP. Indikatif; verifikasi dengan SK.',
        cols: [['TMT Pensiun', 'tmt'], ['Nama', 'nama'], ['NIP', 'nip'], ['Gol.', 'golongan'], ['Jabatan', 'jabatan'], ['Unit', 'unit_kerja'], ['BUP', 'bup']], rows: L.pensiun });
      if (d.available.tmt_gol) m.lists.push({ title: 'Proyeksi kenaikan pangkat reguler periode ' + k.periodeKp + ' (' + L.kp.length + ')', note: 'Masa dalam golongan ≥ 4 tahun. Belum memperhitungkan ijazah, SKP, atau batas golongan jabatan.',
        cols: [['Nama', 'nama'], ['NIP', 'nip'], ['Gol.', 'golongan'], ['Naik ke', 'naikKe'], ['TMT Gol.', 'tmt_gol'], ['Jabatan', 'jabatan'], ['Unit', 'unit_kerja']], rows: L.kp });
    }
    return m;
  }

  function makeReport(format, opt) {
    loading(true);
    withToken('apiLogReport', format, { names: opt.names, filter: filterText() }).then(function (r) {
      if (!r.allowNames) opt.names = false;
      var m = buildModel(opt);
      return format === 'pdf' ? printReport(m) : wordReport(m);
    }).catch(function (err) { toast(err.message); }).finally(function () { loading(false); });
  }

  /* ---------- PDF lewat dialog cetak browser ---------- */
  function printReport(m) {
    var area = clear($('printArea'));
    var tbl = function (cols, rows, keyed) {
      return h('table', {}, h('thead', {}, h('tr', {}, cols.map(function (c) { return h('th', { class: c.num ? 'num' : '', text: c.label || c[0] }); }))),
        h('tbody', {}, rows.length ? rows.map(function (r) {
          return h('tr', {}, cols.map(function (c, i) { return h('td', { class: c.num ? 'num' : '', text: keyed ? (r[c[1]] == null ? '' : r[c[1]]) : r[i] }); }));
        }) : h('tr', {}, h('td', { colspan: cols.length, text: 'Tidak ada data.' }))));
    };
    append(area, h('div', { class: 'rp' },
      h('div', { class: 'rp-head' },
        h('div', {}, h('div', { class: 'rp-title', text: m.title }), h('div', { class: 'rp-sub', text: m.satker }), h('div', { class: 'rp-sub', text: 'Data per ' + m.asOf + ' · Filter: ' + m.filter })),
        h('div', { class: 'rp-meta' }, h('div', { class: 'rp-conf', text: 'RAHASIA' }), h('div', { text: 'Dicetak oleh ' + m.by }), h('div', { text: m.at }))),
      h('h2', { text: 'Ringkasan' }),
      h('div', { class: 'rp-kpi' }, m.kpis.map(function (k) { return h('div', {}, h('span', { text: k[0] }), h('b', { text: k[1] }), h('span', { text: k[2] })); })),
      h('h2', { text: 'Rincian' }),
      m.sections.map(function (s) {
        if (s.na) return h('div', { class: 'rp-sec full' }, h('div', {}, h('h3', { text: s.title }), h('p', { class: 'rp-note', text: s.na })));
        return h('div', { class: 'rp-block' }, h('h3', { text: s.title }), s.sub ? h('p', { class: 'rp-note', text: s.sub }) : null,
          h('div', { class: 'rp-sec' + (s.img && !s.wide ? '' : ' full') }, s.img ? h('img', { src: s.img.url, alt: s.title }) : null, tbl(s.cols, s.rows)));
      }),
      m.lists.map(function (l) { return h('div', {}, h('h2', { text: l.title }), h('p', { class: 'rp-note', text: l.note }), tbl(l.cols, l.rows, true)); }),
      m.quality ? h('p', { class: 'rp-note', text: m.quality }) : null,
      h('div', { class: 'rp-foot', text: 'RAHASIA — Dokumen ini memuat data kepegawaian. Jangan disebarluaskan. Dicetak dari Dashboard Kepegawaian oleh ' + m.by + ', ' + m.at + '.' })));
    document.body.classList.add('printing');
    var done = function () { document.body.classList.remove('printing'); clear($('printArea')); window.removeEventListener('afterprint', done); };
    window.addEventListener('afterprint', done);
    setTimeout(function () { window.print(); }, 150);
  }

  /* ---------- Word (.docx) ---------- */
  function ensureDocx() {
    if (window.docx) return Promise.resolve();
    return new Promise(function (res, rej) {
      var s = document.createElement('script'); s.src = DOCX_URL; s.integrity = DOCX_SRI; s.crossOrigin = 'anonymous';
      s.onload = res; s.onerror = function () { rej(new Error('Pustaka Word gagal dimuat. Periksa koneksi internet.')); };
      document.head.appendChild(s);
    });
  }

  function wordReport(m) {
    return ensureDocx().then(function () {
      var D = window.docx;
      var FONT = 'Arial';
      var run = function (t, o) { o = o || {}; return new D.TextRun({ text: String(t == null ? '' : t), bold: o.bold, size: o.size || 20, color: o.color, font: FONT, italics: o.italics }); };
      var para = function (t, o) { o = o || {}; return new D.Paragraph({ children: [run(t, o)], spacing: { after: o.after == null ? 80 : o.after, before: o.before || 0 }, alignment: o.align, keepNext: !!o.keepNext }); };
      var head = function (t) { return new D.Paragraph({ keepNext: true, children: [run(t, { bold: true, size: 24, color: '0F0F0F' })], spacing: { before: 240, after: 100 },
        border: { bottom: { color: 'CFD8E3', size: 6, style: D.BorderStyle.SINGLE, space: 2 } } }); };
      var cell = function (t, o) { o = o || {}; return new D.TableCell({ children: [new D.Paragraph({ children: [run(t, { bold: o.bold, size: 17 })], alignment: o.right ? D.AlignmentType.RIGHT : D.AlignmentType.LEFT })],
        shading: o.fill ? { fill: o.fill, type: D.ShadingType.CLEAR, color: 'auto' } : undefined, margins: { top: 40, bottom: 40, left: 80, right: 80 } }); };
      var table = function (cols, rows, keyed) {
        var hdr = new D.TableRow({ tableHeader: true, children: cols.map(function (c) { return cell(c.label || c[0], { bold: true, fill: 'E9EEF5', right: c.num }); }) });
        var body = rows.length ? rows.map(function (r) { return new D.TableRow({ cantSplit: true, children: cols.map(function (c, i) { return cell(keyed ? r[c[1]] : r[i], { right: c.num }); }) }); })
          : [new D.TableRow({ children: [new D.TableCell({ columnSpan: cols.length, children: [para('Tidak ada data.')] })] })];
        return new D.Table({ width: { size: 100, type: D.WidthType.PERCENTAGE }, rows: [hdr].concat(body) });
      };
      var dataUrlBytes = function (u) { var b = atob(u.split(',')[1]); var a = new Uint8Array(b.length); for (var i = 0; i < b.length; i++) a[i] = b.charCodeAt(i); return a; };

      var kids = [
        new D.Paragraph({ children: [run('RAHASIA', { bold: true, color: 'C62828', size: 18 })], alignment: D.AlignmentType.RIGHT }),
        para(m.title, { bold: true, size: 34, color: '0F0F0F', after: 40 }),
        para(m.satker, { size: 21, after: 40 }),
        para('Data per ' + m.asOf + '  ·  Filter: ' + m.filter, { size: 18, color: '444444', after: 40 }),
        para('Dicetak oleh ' + m.by + ', ' + m.at, { size: 18, color: '444444' }),
        head('Ringkasan'),
        table([{ label: 'Indikator' }, { label: 'Nilai', num: true }, { label: 'Keterangan' }], m.kpis.map(function (k) { return [k[0], k[1], k[2]]; })),
        head('Rincian')
      ];
      m.sections.forEach(function (s) {
        kids.push(para(s.title, { bold: true, size: 21, before: 160, after: 40, keepNext: true }));
        if (s.sub) kids.push(para(s.sub, { size: 17, color: '555555', italics: true, keepNext: true }));
        if (s.na) { kids.push(para(s.na, { size: 18, color: '555555' })); return; }
        if (s.img) {
          var w = 480, hh = Math.round(s.img.h / s.img.w * w);
          if (hh > 260) { w = Math.round(w * 260 / hh); hh = 260; }
          kids.push(new D.Paragraph({ keepNext: true, children: [new D.ImageRun({ data: dataUrlBytes(s.img.url), transformation: { width: w, height: hh } })], alignment: D.AlignmentType.CENTER, spacing: { after: 60 } }));
        }
        kids.push(table(s.cols, s.rows));
      });
      m.lists.forEach(function (l) { kids.push(head(l.title)); kids.push(para(l.note, { size: 17, color: '555555', italics: true })); kids.push(table(l.cols, l.rows, true)); });
      if (m.quality) kids.push(para(m.quality, { size: 17, color: '555555', before: 160 }));

      var doc = new D.Document({
        creator: 'Dashboard Kepegawaian', title: m.title, description: 'Laporan kepegawaian (RAHASIA)',
        sections: [{
          properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 1000, bottom: 1000, left: 1000, right: 1000 } } },
          footers: { default: new D.Footer({ children: [new D.Paragraph({ alignment: D.AlignmentType.CENTER, children: [
            run('RAHASIA — jangan disebarluaskan · ' + m.satker + ' · Halaman ', { size: 15, color: '666666' }),
            new D.TextRun({ children: [D.PageNumber.CURRENT], size: 15, color: '666666', font: FONT }),
            run(' dari ', { size: 15, color: '666666' }),
            new D.TextRun({ children: [D.PageNumber.TOTAL_PAGES], size: 15, color: '666666', font: FONT })] })] }) },
          children: kids
        }]
      });
      return D.Packer.toBlob(doc).then(function (blob) {
        var dt = new Date(), name = 'Laporan_Kepegawaian_' + dt.getFullYear() + '-' + pad(dt.getMonth() + 1) + '-' + pad(dt.getDate()) + '.docx';
        var a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = name;
        document.body.appendChild(a); a.click(); a.remove();
        setTimeout(function () { URL.revokeObjectURL(a.href); }, 4000);
        toast('Laporan Word diunduh: ' + name);
      });
    });
  }

  /* ================= PETA JABATAN ================= */
  var PETA_CHARTS = [];
  $('btnPetaRefresh').addEventListener('click', loadPeta);
  $('petaBasis').addEventListener('change', loadPeta);
  ['petaKelompok', 'petaStatus'].forEach(function (id) { $(id).addEventListener('change', renderPeta); });
  $('petaCari').addEventListener('input', function () { clearTimeout(S.petaT); S.petaT = setTimeout(renderPeta, 250); });

  function loadPeta() {
    loading(true);
    withToken('apiGetPetaJabatan', $('petaBasis').value).then(function (d) { S.peta = d; renderPeta(); })
      .catch(function (e) { toast(e.message); }).finally(function () { loading(false); });
  }

  /* ---------- Bagan peta jabatan (SVG murni, bisa diunduh) ---------- */
  var SVGNS = 'http://www.w3.org/2000/svg';
  function sv(tag, attrs, text) {
    var el = document.createElementNS(SVGNS, tag);
    Object.keys(attrs || {}).forEach(function (k) { el.setAttribute(k, attrs[k]); });
    if (text != null) el.textContent = text;
    return el;
  }
  function selColor(x) { return x < 0 ? '#b3261e' : x > 0 ? '#8a5300' : '#0a7a33'; }

  function renderBagan(d) {
    var wrap = clear($('baganWrap'));
    if (!d.bagan) return;
    var U = {}; d.bagan.forEach(function (u) { U[u.kode] = u; });
    var head = function (u) { return u.rows.filter(function (r) { return r.head; })[0]; };
    var body = function (u) { return u.rows.filter(function (r) { return !r.head; }); };
    $('baganNote').textContent = 'B = kondisi eksisting dari data pegawai' + (d.alokasi ? ' · ' + d.alokasi + ' pegawai yang unitnya tidak tercatat dialokasikan otomatis ke unit sesuai kebutuhan' : '') + ' · Sumber kebutuhan: Kepmen ' + d.sk.nomor;

    var W = 1200, ROW = 19, F = 'Plus Jakarta Sans, Arial, sans-serif';
    var svg = sv('svg', { xmlns: SVGNS, viewBox: '0 0 ' + W + ' 100', 'font-family': F, role: 'img', 'aria-label': 'Bagan peta jabatan Direktorat Pembelajaran dan Kemahasiswaan' });
    svg.appendChild(sv('rect', { x: 0, y: 0, width: W, height: 100, fill: '#ffffff', id: 'bgRect' }));
    var g = sv('g', { transform: 'translate(0,0)' }); svg.appendChild(g);

    // Judul
    g.appendChild(sv('text', { x: 20, y: 30, 'font-size': 18, 'font-weight': 700, fill: '#0F0F0F' }, 'PETA JABATAN DIREKTORAT PEMBELAJARAN DAN KEMAHASISWAAN'));
    g.appendChild(sv('text', { x: 20, y: 50, 'font-size': 11, fill: '#5b6675' }, 'Kebutuhan (K) sesuai Kepmen Diktisaintek ' + d.sk.nomor + (d.basis === 'update' && (d.updates || []).length ? ' dan pembaruan formasi instansi pembina (*)' : '') + ' · B = kondisi eksisting' + (d.dataPer ? ' (data ' + d.dataPer + ')' : '')));

    function box(x, y, w, h, title, sub, hr) {
      g.appendChild(sv('rect', { x: x, y: y, width: w, height: h, fill: '#0F0F0F', rx: 6 }));
      g.appendChild(sv('text', { x: x + w / 2, y: y + 17, 'text-anchor': 'middle', 'font-size': 11.5, 'font-weight': 700, fill: '#ffffff' }, title));
      g.appendChild(sv('text', { x: x + w / 2, y: y + 33, 'text-anchor': 'middle', 'font-size': 10.5, fill: '#F9DA00' }, sub));
      if (hr) {
        var sel = hr.b - hr.k;
        g.appendChild(sv('text', { x: x + w - 8, y: y + 33, 'text-anchor': 'end', 'font-size': 10, fill: sel < 0 ? '#ff9a92' : '#9be3b0' }, 'B ' + hr.b + ' / K ' + hr.k));
      }
    }
    function table(x, y, w, title, rows) {
      var cols = [{ t: 'No', w: 26, a: 'middle' }, { t: title, w: w - 26 - 40 - 36 - 36 - 40, a: 'start' }, { t: 'KLS', w: 40, a: 'middle' }, { t: 'B', w: 36, a: 'middle' }, { t: 'K', w: 36, a: 'middle' }, { t: '+/-', w: 40, a: 'middle' }];
      var cx = [], acc = x; cols.forEach(function (c) { cx.push(acc); acc += c.w; });
      var tot = { b: 0, k: 0 };
      var cell = function (ci, yy, text, opt) {
        opt = opt || {};
        var c = cols[ci], tx = c.a === 'middle' ? cx[ci] + c.w / 2 : cx[ci] + 5;
        g.appendChild(sv('text', { x: tx, y: yy + 13, 'text-anchor': c.a, 'font-size': opt.size || 10.5, 'font-weight': opt.bold ? 700 : 400, fill: opt.fill || '#1b2430' }, text));
      };
      g.appendChild(sv('rect', { x: x, y: y, width: w, height: ROW, fill: '#FFF1C7' }));
      cols.forEach(function (c, i) { cell(i, y, c.t, { bold: true }); });
      rows.forEach(function (r, i) {
        var yy = y + ROW * (i + 1), sel = r.b - r.k; tot.b += r.b; tot.k += r.k;
        if (sel < 0) g.appendChild(sv('rect', { x: x, y: yy, width: w, height: ROW, fill: '#fdf1f0' }));
        var name = r.nama.length > 46 ? r.nama.slice(0, 45) + '…' : r.nama;
        cell(0, yy, String(i + 1)); cell(1, yy, name); cell(2, yy, String(r.kelas)); cell(3, yy, String(r.b));
        cell(4, yy, String(r.k) + (r.upd ? '*' : ''), r.upd ? { bold: true, fill: '#0069F6' } : null);
        cell(5, yy, (sel > 0 ? '+' : '') + sel, { bold: true, fill: selColor(sel) });
      });
      var yT = y + ROW * (rows.length + 1);
      g.appendChild(sv('rect', { x: x, y: yT, width: w, height: ROW, fill: '#FFF8E1' }));
      cell(1, yT, 'Jumlah', { bold: true }); cell(3, yT, String(tot.b), { bold: true }); cell(4, yT, String(tot.k), { bold: true });
      cell(5, yT, ((tot.b - tot.k) > 0 ? '+' : '') + (tot.b - tot.k), { bold: true, fill: selColor(tot.b - tot.k) });
      var hT = ROW * (rows.length + 2);
      g.appendChild(sv('rect', { x: x, y: y, width: w, height: hT, fill: 'none', stroke: '#D9C98A', 'stroke-width': 1 }));
      for (var i = 1; i < rows.length + 2; i++) g.appendChild(sv('line', { x1: x, y1: y + ROW * i, x2: x + w, y2: y + ROW * i, stroke: '#F0E5BF', 'stroke-width': 1 }));
      cx.slice(1).forEach(function (xx) { g.appendChild(sv('line', { x1: xx, y1: y, x2: xx, y2: y + hT, stroke: '#F0E5BF', 'stroke-width': 1 })); });
      return y + hT;
    }
    var line = function (x1, y1, x2, y2) { g.appendChild(sv('line', { x1: x1, y1: y1, x2: x2, y2: y2, stroke: '#0F0F0F', 'stroke-width': 1.6 })); };

    // Direktur
    var dirH = head(U.DIR) || U.DIR.rows[0];
    var dx = 330, dy = 72, dw = 420, bh = 40;
    box(dx, dy, dw, bh, 'DIREKTUR PEMBELAJARAN DAN KEMAHASISWAAN', 'Kelas = ' + dirH.kelas, dirH);

    // Rekapitulasi (kanan atas)
    var jf = 0, jfK = 0, pl = 0, plK = 0;
    [U.JF, U.PM, U.TU].forEach(function (u) { body(u).forEach(function (r) { if (/\b(Ahli|Terampil|Mahir|Penyelia|Pemula)\b/.test(r.nama)) { jf += r.b; jfK += r.k; } else { pl += r.b; plK += r.k; } }); });
    var hp = head(U.PM), ht = head(U.TU);
    var rek = [['JPT Pratama', dirH.b, dirH.k], ['Administrator', hp.b, hp.k], ['Pengawas', ht.b, ht.k], ['JF', jf, jfK], ['Pelaksana', pl, plK]];
    rek.push(['Jumlah', rek.reduce(function (a, r) { return a + r[1]; }, 0), rek.reduce(function (a, r) { return a + r[2]; }, 0)]);
    var rx = 920, ry = 18, rw = 260, rr = 17;
    g.appendChild(sv('rect', { x: rx, y: ry, width: rw, height: rr, fill: '#FFF1C7' }));
    [['Rekapitulasi', rx + 6, 'start'], ['B', rx + 150, 'middle'], ['K', rx + 190, 'middle'], ['+/-', rx + 232, 'middle']].forEach(function (c) { g.appendChild(sv('text', { x: c[1], y: ry + 12.5, 'text-anchor': c[2], 'font-size': 10.5, 'font-weight': 700, fill: '#1b2430' }, c[0])); });
    rek.forEach(function (r, i) {
      var yy = ry + rr * (i + 1), sel = r[1] - r[2], last = i === rek.length - 1;
      if (last) g.appendChild(sv('rect', { x: rx, y: yy, width: rw, height: rr, fill: '#FFF8E1' }));
      [[r[0], rx + 6, 'start', '#1b2430'], [r[1], rx + 150, 'middle', '#1b2430'], [r[2], rx + 190, 'middle', '#1b2430'], [(sel > 0 ? '+' : '') + sel, rx + 232, 'middle', selColor(sel)]].forEach(function (c, j) {
        g.appendChild(sv('text', { x: c[1], y: yy + 12.5, 'text-anchor': c[2], 'font-size': 10.5, 'font-weight': last || j === 3 ? 700 : 400, fill: c[3] }, String(c[0])));
      });
      g.appendChild(sv('line', { x1: rx, y1: yy, x2: rx + rw, y2: yy, stroke: '#F0E5BF' }));
    });
    g.appendChild(sv('rect', { x: rx, y: ry, width: rw, height: rr * (rek.length + 1), fill: 'none', stroke: '#D9C98A' }));

    // Kelompok JF (kanan, di bawah garis Direktur)
    var midX = dx + dw / 2, jfY = dy + bh + 60, jfX = 640, jfW = 540;
    line(midX, dy + bh, midX, jfY + 10); line(midX, jfY + 10, jfX, jfY + 10);
    var jfEnd = table(jfX, jfY, jfW, 'Kelompok Jabatan Fungsional', body(U.JF));

    // Dua unit di bawah
    var uY = Math.max(jfEnd, jfY + 40) + 50, ux1 = 20, ux2 = 640, uw = 540;
    var busY = uY - 25;
    line(midX, jfY + 10, midX, busY); line(ux1 + uw / 2, busY, ux2 + uw / 2, busY);
    line(ux1 + uw / 2, busY, ux1 + uw / 2, uY); line(ux2 + uw / 2, busY, ux2 + uw / 2, uY);
    box(ux1, uY, uw, bh, 'KEPALA SUBDIREKTORAT PENJAMINAN MUTU', 'Kelas = ' + hp.kelas, hp);
    box(ux2, uY, uw, bh, 'KEPALA SUBBAGIAN TATA USAHA', 'Kelas = ' + ht.kelas, ht);
    var e1 = table(ux1, uY + bh + 10, uw, 'Jabatan', body(U.PM));
    var e2 = table(ux2, uY + bh + 10, uw, 'Jabatan', body(U.TU));
    var H = Math.max(e1, e2) + 40;
    var ups = d.basis === 'update' ? (d.updates || []) : [];
    var surat = {}; ups.forEach(function (u) { surat[u.nomor_surat + (u.tanggal_surat ? ' tanggal ' + u.tanggal_surat : '') + (u.instansi ? ' (' + u.instansi + ')' : '')] = 1; });
    if (ups.length) { H += 16; g.appendChild(sv('text', { x: 20, y: H - 30, 'font-size': 9.5, fill: '#0069F6' }, '* Kebutuhan diperbarui berdasarkan persetujuan instansi pembina: ' + Object.keys(surat).join('; ') + '.')); }
    g.appendChild(sv('text', { x: 20, y: H - 14, 'font-size': 9.5, fill: '#5b6675' }, 'Warna +/-: merah = kurang dari kebutuhan, hijau = sesuai, cokelat = melebihi. Baris berlatar merah muda = formasi belum terpenuhi. Dicetak dari Dashboard Kepegawaian.'));
    svg.setAttribute('viewBox', '0 0 ' + W + ' ' + H);
    svg.querySelector('#bgRect').setAttribute('height', H);
    svg.setAttribute('width', W); svg.setAttribute('height', H);
    wrap.appendChild(svg);
    S.baganSvg = svg;
  }

  function baganSvgText() { return new XMLSerializer().serializeToString(S.baganSvg); }
  function downloadBlob(blob, name) {
    var a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = name;
    document.body.appendChild(a); a.click(); a.remove(); setTimeout(function () { URL.revokeObjectURL(a.href); }, 4000);
  }
  function dateTag() { var d = new Date(); return d.getFullYear() + '-' + ('0' + (d.getMonth() + 1)).slice(-2) + '-' + ('0' + d.getDate()).slice(-2); }
  $('btnBaganSvg').addEventListener('click', function () {
    if (!S.baganSvg) return;
    downloadBlob(new Blob([baganSvgText()], { type: 'image/svg+xml' }), 'Peta_Jabatan_Belmawa_' + dateTag() + '.svg');
  });
  $('btnBaganPng').addEventListener('click', function () {
    if (!S.baganSvg) return;
    var w = Number(S.baganSvg.getAttribute('width')), hh = Number(S.baganSvg.getAttribute('height')), scale = 2;
    var img = new Image();
    img.onload = function () {
      var cv = document.createElement('canvas'); cv.width = w * scale; cv.height = hh * scale;
      var ctx = cv.getContext('2d'); ctx.fillStyle = '#fff'; ctx.fillRect(0, 0, cv.width, cv.height); ctx.drawImage(img, 0, 0, cv.width, cv.height);
      cv.toBlob(function (b) { downloadBlob(b, 'Peta_Jabatan_Belmawa_' + dateTag() + '.png'); toast('Gambar peta jabatan diunduh.'); }, 'image/png');
    };
    img.onerror = function () { toast('Gagal membuat gambar. Coba unduh SVG.'); };
    img.src = 'data:image/svg+xml;charset=utf-8,' + encodeURIComponent(baganSvgText());
  });

  function renderUpdInfo(d) {
    var box = $('petaUpdInfo'), ups = d.updates || [];
    var changed = d.rows.filter(function (r) { return r.update; });
    if (d.basis !== 'update') {
      box.className = 'msg'; box.textContent = 'Menampilkan kebutuhan sesuai SK 181/M/KEP/2026 tanpa pembaruan.' + (ups.length ? ' Ada ' + ups.length + ' pembaruan formasi yang tidak diterapkan; pilih "K terupdate" untuk menerapkannya.' : '');
      return;
    }
    if (!ups.length) { box.className = 'msg'; box.textContent = 'Belum ada pembaruan formasi. Kebutuhan mengikuti SK 181/M/KEP/2026.'; return; }
    var bySurat = {};
    changed.forEach(function (r) { var k = r.update.nomor + (r.update.tanggal ? ' (' + r.update.tanggal + ')' : '') + (r.update.instansi ? ' · ' + r.update.instansi : ''); (bySurat[k] = bySurat[k] || []).push(r.nama + ': ' + (r.baru ? 'baru' : r.kSk) + ' → ' + r.k); });
    box.className = 'msg ok'; clear(box);
    append(box, [h('b', { text: 'Peta terupdate. ' }), 'Kebutuhan berikut menggantikan angka SK:']);
    Object.keys(bySurat).forEach(function (k) { append(box, h('div', {}, h('span', { text: 'Dasar ' + k + ' — ' }), bySurat[k].join(' · '))); });
  }

  function renderFormasi(d) {
    var card = $('formasiCard'), canEdit = !!d.canEdit;
    show(card, canEdit); if (!canEdit) return;
    var t = clear($('tblFormasi')), ups = d.updates || [];
    renderLandasan(ups);
    append(t, h('thead', {}, h('tr', {}, ['Jabatan', 'Kelas', 'Kebutuhan', 'Dasar surat', 'Instansi', 'Diubah', ''].map(function (x, i) { return h('th', { class: i === 1 || i === 2 ? 'num' : '', text: x }); }))));
    var tb = h('tbody');
    if (!ups.length) tb.appendChild(h('tr', {}, h('td', { colspan: 7, class: 'muted', text: 'Belum ada pembaruan formasi.' })));
    ups.forEach(function (u) {
      tb.appendChild(h('tr', {}, h('td', {}, h('b', { text: u.jabatan }), u.keterangan ? h('div', { class: 'unit-split', text: u.keterangan }) : null),
        h('td', { class: 'num', text: u.kelas }), h('td', { class: 'num', text: u.kebutuhan }),
        h('td', { text: u.nomor_surat + (u.tanggal_surat ? ' · ' + u.tanggal_surat : '') }), h('td', { text: u.instansi }),
        h('td', { class: 'unit-split', text: (u.diubah_oleh || '') + (u.waktu ? ' · ' + u.waktu : '') }),
        h('td', {}, h('div', { class: 'row' }, h('button', { class: 'btn ghost sm', text: 'Ubah', onclick: function () { formasiForm(u); } }),
          h('button', { class: 'btn ghost sm', text: 'Hapus', onclick: function () {
            confirmModal('Hapus pembaruan formasi', [h('p', { text: 'Kebutuhan ' + u.jabatan + ' akan kembali mengikuti SK 181/M/KEP/2026.' })], 'Hapus', function () {
              loading(true); withToken('apiDeleteFormasi', u.jabatan).then(function () { toast('Pembaruan formasi dihapus.'); loadPeta(); })
                .catch(function (e) { toast(e.message); }).finally(function () { loading(false); });
            }, true);
          } })))));
    });
    t.appendChild(tb);
  }

  /** Daftar landasan perubahan (surat dasar) — dikelompokkan per nomor surat. */
  function renderLandasan(ups) {
    var t = clear($('tblLandasan')), g = {}, order = [];
    ups.forEach(function (u) {
      var k = u.nomor_surat || '(tanpa nomor)';
      if (!g[k]) { g[k] = { nomor: u.nomor_surat, tanggal: u.tanggal_surat, instansi: u.instansi, keterangan: u.keterangan, jab: [], waktu: u.waktu, oleh: u.diubah_oleh }; order.push(k); }
      g[k].jab.push(u.jabatan + ' → ' + u.kebutuhan);
    });
    append(t, h('thead', {}, h('tr', {}, ['Surat dasar', 'Tanggal', 'Instansi', 'Perihal / keterangan', 'Jabatan yang diubah', ''].map(function (x) { return h('th', { text: x }); }))));
    var tb = h('tbody');
    if (!order.length) tb.appendChild(h('tr', {}, h('td', { colspan: 6, class: 'muted', text: 'Belum ada landasan perubahan. Peta mengikuti SK 181/M/KEP/2026.' })));
    order.forEach(function (k) {
      var L = g[k];
      tb.appendChild(h('tr', {}, h('td', {}, h('b', { text: L.nomor || '—' })), h('td', { text: L.tanggal || '—' }), h('td', { text: L.instansi || '—' }),
        h('td', { class: 'wraptxt', text: L.keterangan || '—' }), h('td', { class: 'wraptxt' }, h('b', { text: L.jab.length + ' jabatan: ' }), L.jab.join(' · ')),
        h('td', {}, h('div', { class: 'row' }, h('button', { class: 'btn ghost sm', text: 'Ubah landasan', onclick: function () { landasanForm(L); } }),
          h('button', { class: 'btn ghost sm', text: 'Hapus', onclick: function () {
            confirmModal('Hapus landasan ' + L.nomor, [h('p', { text: 'Seluruh perubahan kebutuhan yang didasarkan pada surat ini (' + L.jab.length + ' jabatan) akan dihapus, dan kebutuhannya kembali mengikuti SK 181/M/KEP/2026.' })], 'Hapus landasan', function () {
              loading(true); withToken('apiDeleteLandasan', L.nomor).then(function () { toast('Landasan ' + L.nomor + ' dihapus.'); loadPeta(); })
                .catch(function (e) { toast(e.message); }).finally(function () { loading(false); });
            }, true);
          } })))));
    });
    t.appendChild(tb);
  }
  function landasanForm(L) {
    var f = { nomor: h('input', { value: L.nomor || '', maxlength: 80 }), tanggal: h('input', { value: L.tanggal || '', maxlength: 40, placeholder: 'mis. 17 November 2026' }),
      instansi: h('input', { value: L.instansi || '', maxlength: 80 }), ket: h('textarea', { maxlength: 200, rows: 2 }) };
    f.ket.value = L.keterangan || '';
    var err = h('div', { class: 'msg err hidden' });
    openModal([h('h3', { text: 'Ubah landasan perubahan peta jabatan' }),
      h('p', { class: 'hint', text: 'Perubahan berlaku untuk ' + L.jab.length + ' jabatan yang memakai surat ini: ' + L.jab.join(' · ') }),
      h('label', {}, 'Nomor surat persetujuan / rekomendasi / keputusan', f.nomor), h('label', {}, 'Tanggal surat', f.tanggal),
      h('label', {}, 'Instansi penerbit', f.instansi), h('label', {}, 'Perihal / keterangan', f.ket), err,
      h('div', { class: 'row end' }, h('button', { class: 'btn ghost', text: 'Batal', onclick: closeModal }),
        h('button', { class: 'btn primary', text: 'Simpan', onclick: function () {
          loading(true);
          withToken('apiSaveLandasan', L.nomor, { nomor_surat: f.nomor.value, tanggal_surat: f.tanggal.value, instansi: f.instansi.value, keterangan: f.ket.value })
            .then(function () { closeModal(); toast('Landasan diperbarui.'); loadPeta(); })
            .catch(function (e) { msg(err, e.message, 'err'); }).finally(function () { loading(false); });
        } }))]);
  }

  $('btnFormasiAdd').addEventListener('click', function () { formasiForm(null); });
  function formasiForm(u) {
    var d = S.peta || { rows: [] };
    var dl = h('datalist', { id: 'dlJab' }, d.rows.filter(function (r) { return r.kelompok !== 'Struktural'; }).map(function (r) { return h('option', { value: r.nama }); }));
    var f = {
      jabatan: h('input', { list: 'dlJab', value: u ? u.jabatan : '', maxlength: 120, placeholder: 'mis. Analis Kebijakan Ahli Muda' }),
      kelas: h('input', { type: 'number', min: 1, max: 17, value: u ? u.kelas : '' }),
      kebutuhan: h('input', { type: 'number', min: 0, max: 999, value: u ? u.kebutuhan : '' }),
      nomor: h('input', { value: u ? u.nomor_surat : '', maxlength: 80, placeholder: 'mis. B/5676/M.SM.01.00/2026' }),
      tanggal: h('input', { value: u ? u.tanggal_surat : '', maxlength: 40, placeholder: 'mis. 17 November 2026' }),
      instansi: h('input', { value: u ? u.instansi : 'Kementerian PANRB', maxlength: 80 }),
      ket: h('input', { value: u ? u.keterangan : '', maxlength: 200 })
    };
    var info = h('p', { class: 'hint' });
    var sync = function () {
      var r = d.rows.filter(function (x) { return x.nama.toLowerCase() === f.jabatan.value.trim().toLowerCase(); })[0];
      if (r) { if (!f.kelas.value) f.kelas.value = r.kelas; info.textContent = 'Kebutuhan saat ini: ' + r.k + (r.kSk != null && r.update ? ' (SK: ' + (r.baru ? '—' : r.kSk) + ')' : ' (sesuai SK)') + ' · kelas ' + r.kelas + '.'; }
      else info.textContent = f.jabatan.value ? 'Jabatan belum ada di peta; akan ditambahkan ke Kelompok Jabatan Fungsional.' : '';
    };
    f.jabatan.addEventListener('change', sync); f.jabatan.addEventListener('input', sync);
    var err = h('div', { class: 'msg err hidden' });
    openModal([h('h3', { text: u ? 'Ubah pembaruan formasi' : 'Tambah pembaruan formasi' }), dl,
      h('label', {}, 'Nama jabatan (dengan jenjang)', f.jabatan), info,
      h('div', { class: 'row' }, h('label', {}, 'Kelas jabatan', f.kelas), h('label', {}, 'Kebutuhan baru', f.kebutuhan)),
      h('label', {}, 'Nomor surat persetujuan/rekomendasi', f.nomor), h('label', {}, 'Tanggal surat', f.tanggal),
      h('label', {}, 'Instansi', f.instansi), h('label', {}, 'Keterangan (opsional)', f.ket), err,
      h('div', { class: 'row end' }, h('button', { class: 'btn ghost', text: 'Batal', onclick: closeModal }),
        h('button', { class: 'btn primary', text: 'Simpan', onclick: function () {
          loading(true);
          withToken('apiSaveFormasi', { jabatan: f.jabatan.value, kelas: f.kelas.value, kebutuhan: f.kebutuhan.value, nomor_surat: f.nomor.value, tanggal_surat: f.tanggal.value, instansi: f.instansi.value, keterangan: f.ket.value })
            .then(function () { closeModal(); toast('Formasi tersimpan.'); loadPeta(); })
            .catch(function (e) { msg(err, e.message, 'err'); }).finally(function () { loading(false); });
        } }))]);
    sync();
  }

  function statusOf(r) { return r.selisih < 0 ? 'kurang' : r.selisih > 0 ? 'lebih' : 'pas'; }
  function statusPill(r) {
    var st = statusOf(r);
    var txt = st === 'kurang' ? '▼ Kurang ' + (-r.selisih) : st === 'lebih' ? '▲ Lebih ' + r.selisih : '✓ Terpenuhi';
    return h('span', { class: 'st ' + st, text: txt });
  }

  function renderPeta() {
    var d = S.peta; if (!d) return;
    $('petaSk').textContent = 'Sesuai Keputusan Menteri Nomor ' + d.sk.nomor + ' tanggal ' + d.sk.tanggal + ' · Kondisi eksisting dari data pegawai' +
      (d.dataPer ? ' impor ' + d.dataPer : '') + ' (' + fmt(d.pegawaiTotal) + ' pegawai' + (d.filteredBelmawa ? ' Direktorat Belmawa' : '') + ')' +
      (d.alihDaya ? ' · ' + fmt(d.alihDaya) + ' tenaga alih daya tidak dihitung karena bukan formasi ASN' : '');
    renderUpdInfo(d); renderFormasi(d);
    var kel = $('petaKelompok').value, stF = $('petaStatus').value, q = $('petaCari').value.trim().toLowerCase();
    var rows = d.rows.filter(function (r) {
      if (kel && r.kelompok !== kel) return false;
      if (stF && statusOf(r) !== stF) return false;
      if (q) {
        var hay = (r.nama + ' ' + (r.pegawai || []).map(function (p) { return p.nama + ' ' + p.nip; }).join(' ')).toLowerCase();
        if (hay.indexOf(q) < 0) return false;
      }
      return true;
    });

    // KPI (mengikuti filter kelompok, tidak terpengaruh filter status/cari)
    var base = d.rows.filter(function (r) { return !kel || r.kelompok === kel; });
    var sum = function (arr, f) { return arr.reduce(function (a, r) { return a + f(r); }, 0); };
    var K = sum(base, function (r) { return r.k; }), B = sum(base, function (r) { return Math.min(r.b, r.k); });
    var kurang = sum(base, function (r) { return Math.max(0, r.k - r.b); }), lebih = sum(base, function (r) { return Math.max(0, r.b - r.k); });
    var pas = base.filter(function (r) { return r.b >= r.k; }).length;
    var tile = function (label, val, sub, cls) { return h('div', { class: 'kpi' }, h('div', { class: 'k-label', text: label }), h('div', { class: 'k-val', text: val }), h('div', { class: 'k-sub ' + (cls || ''), text: sub || '' })); };
    append(clear($('petaKpis')), [
      tile('Kebutuhan (K)', fmt(K), base.length + ' jabatan' + (kel ? ' ' + kel.toLowerCase() : '')),
      tile('Kondisi eksisting (B)', fmt(sum(base, function (r) { return r.b; })), 'pegawai yang jabatannya sesuai peta'),
      tile('Keterisian', K ? Math.round(B / K * 100) + '%' : '—', fmt(B) + ' dari ' + fmt(K) + ' formasi terisi'),
      tile('Kekurangan', fmt(kurang), kurang ? '▼ formasi belum terisi' : 'Tidak ada', kurang ? 'status-warn' : ''),
      tile('Kelebihan', fmt(lebih), lebih ? '▲ melebihi kebutuhan' : 'Tidak ada'),
      tile('Jabatan terpenuhi', pas + ' / ' + base.length, base.length ? Math.round(pas / base.length * 100) + '% jabatan' : '')
    ]);

    // Grafik
    PETA_CHARTS.forEach(function (c) { try { c.destroy(); } catch (e) {} }); PETA_CHARTS = [];
    var box = clear($('petaChartBox'));
    box.style.height = Math.max(160, rows.length * 34 + 60) + 'px';
    $('petaChartSub').textContent = rows.length + ' jabatan · diurutkan menurut kelompok dan kelas jabatan';
    if (rows.length) {
      var cv = h('canvas', { role: 'img', 'aria-label': 'Kebutuhan dan kondisi eksisting per jabatan' }); box.appendChild(cv);
      var o = baseOpts(true); o.interaction = { mode: 'index', intersect: false, axis: 'y' };
      o.plugins.tooltip.displayColors = true;
      o.plugins.tooltip.callbacks.label = function (ctx) { return ctx.dataset.label + ': ' + fmt(ctx.parsed.x); };
      o.plugins.tooltip.callbacks.afterBody = function (items) { var r = rows[items[0].dataIndex]; return r.selisih < 0 ? 'Kurang ' + (-r.selisih) : r.selisih > 0 ? 'Lebih ' + r.selisih : 'Terpenuhi'; };
      o.scales.y.ticks.callback = function (v) { var r = rows[v]; var l = r.nama + ' (' + r.kelas + ')'; return l.length > 48 ? l.slice(0, 47) + '…' : l; };
      PETA_CHARTS.push(new Chart(cv, { type: 'bar', options: o, data: { labels: rows.map(function (r) { return r.nama + ' (kelas ' + r.kelas + ')'; }), datasets: [
        { label: 'K (kebutuhan)', data: rows.map(function (r) { return r.k; }), backgroundColor: COLORS.muted, borderRadius: 4, borderSkipped: 'start', maxBarThickness: 12, categoryPercentage: .8, barPercentage: .9 },
        { label: 'B (eksisting)', data: rows.map(function (r) { return r.b; }), backgroundColor: COLORS.s1, borderRadius: 4, borderSkipped: 'start', maxBarThickness: 13, categoryPercentage: .8, barPercentage: .9 }] }, plugins: [VALUE_LABELS] }));
    }
    var kb = clear($('petaKelasBox'));
    var kelasRows = {};
    base.forEach(function (r) { var o2 = kelasRows[r.kelas] = kelasRows[r.kelas] || { k: 0, b: 0 }; o2.k += r.k; o2.b += r.b; });
    var kk = Object.keys(kelasRows).map(Number).sort(function (a, b) { return b - a; });
    var cv2 = h('canvas', { role: 'img', 'aria-label': 'Kebutuhan dan kondisi eksisting per kelas jabatan' }); kb.appendChild(cv2);
    var o2 = baseOpts(false); o2.interaction = { mode: 'index', intersect: false }; o2.plugins.tooltip.displayColors = true;
    o2.plugins.tooltip.callbacks.label = function (ctx) { return ctx.dataset.label + ': ' + fmt(ctx.parsed.y); };
    PETA_CHARTS.push(new Chart(cv2, { type: 'bar', options: o2, data: { labels: kk.map(function (k) { return 'Kelas ' + k; }), datasets: [
      { label: 'K (kebutuhan)', data: kk.map(function (k) { return kelasRows[k].k; }), backgroundColor: COLORS.muted, borderRadius: 4, borderSkipped: 'start', maxBarThickness: 26 },
      { label: 'B (eksisting)', data: kk.map(function (k) { return kelasRows[k].b; }), backgroundColor: COLORS.s1, borderRadius: 4, borderSkipped: 'start', maxBarThickness: 26 }] }, plugins: [VALUE_LABELS] }));

    renderBagan(d);

    // Tabel rincian
    var t = clear($('tblPeta'));
    var cols = ['Kelas', 'Jabatan', 'Kelompok', 'K', 'B', 'Status', 'B (SK)', d.showNames ? 'Pegawai (kondisi eksisting)' : null].filter(Boolean);
    append(t, h('thead', {}, h('tr', {}, cols.map(function (c, i) { return h('th', { class: ['K', 'B', 'B (SK)', 'Kelas'].indexOf(c) >= 0 ? 'num' : '', text: c }); }))));
    var tb = h('tbody');
    if (!rows.length) tb.appendChild(h('tr', {}, h('td', { colspan: cols.length, class: 'muted', text: 'Tidak ada jabatan yang sesuai filter.' })));
    rows.forEach(function (r) {
      var split = r.units.length > 1 ? h('div', { class: 'unit-split', text: r.units.map(function (u) { return u.unit.replace('Subdirektorat ', 'Subdit ').replace('Subbagian ', 'Subbag ') + ': K ' + u.k; }).join(' · ') }) : h('div', { class: 'unit-split', text: r.units[0].unit });
      var cells = [h('td', { class: 'num', text: r.kelas }), h('td', {}, h('b', { text: r.nama }),
          r.update ? h('span', { class: 'upd-badge', text: 'diperbarui', title: 'Dasar: ' + r.update.nomor + ' (' + r.update.tanggal + ') · ' + r.update.instansi }) : null, split), h('td', { text: r.kelompok }),
        h('td', { class: 'num' }, r.update ? [h('span', { class: 'k-old', text: r.baru ? 'baru' : r.kSk, title: 'Kebutuhan menurut SK 181/M/KEP/2026' }), h('b', { text: r.k })] : String(r.k)),
        h('td', { class: 'num', text: r.b }), h('td', {}, statusPill(r)), h('td', { class: 'num', text: r.bSk })];
      if (d.showNames) {
        var td = h('td');
        if (!r.pegawai.length) td.appendChild(h('span', { class: 'muted', text: '— belum ada pegawai' }));
        else {
          var list = h('ol', { class: 'names' }, r.pegawai.map(function (p) {
            var beda = p.kelas && Number(p.kelas) !== Number(r.kelas);
            return h('li', {}, p.nama, h('span', { class: 'muted', text: ' · ' + (p.nip || '-') + (p.golongan ? ' · ' + p.golongan : '') + (p.kedudukan && p.kedudukan !== 'Aktif' ? ' · ' + p.kedudukan : '') }),
              beda ? h('span', { class: 'st lebih', text: 'kelas ' + p.kelas + ' ≠ ' + r.kelas, title: 'Kelas jabatan di data pegawai berbeda dengan peta jabatan' }) : null);
          }));
          if (r.pegawai.length > 3) {
            show(list, false);
            var btn = h('button', { class: 'link-btn', type: 'button', text: 'Lihat ' + r.pegawai.length + ' nama', onclick: function () { var on = list.classList.contains('hidden'); show(list, on); btn.textContent = on ? 'Sembunyikan' : 'Lihat ' + r.pegawai.length + ' nama'; } });
            append(td, [btn, list]);
          } else td.appendChild(list);
        }
        cells.push(td);
      }
      tb.appendChild(h('tr', {}, cells));
    });
    t.appendChild(tb);

    var oc = $('petaOutsideCard');
    show(oc, !!(d.showNames && d.outside && d.outside.length));
    if (d.showNames && d.outside) {
      $('petaOutsideTitle').textContent = 'Pegawai dengan jabatan di luar peta jabatan (' + d.outside.length + ')';
      var t2 = clear($('tblPetaOut'));
      append(t2, dataTable([['Nama', 'nama'], ['NIP', 'nip'], ['Jabatan di data pegawai', 'jabatan'], ['Kelas', 'kelas', 1], ['Gol.', 'golongan']], d.outside).childNodes);
    }
  }

  /* ================= LAYANAN KEPEGAWAIAN ================= */
  S.layPanel = 'kgb';
  $('btnLayRefresh').addEventListener('click', loadLayanan);
  $('btnLayNominatif').addEventListener('click', function () { if (S.lay) nominatifForm(); else toast('Data layanan belum dimuat.'); });
  function switchLayPanel(p, filt) {
    S.layPanel = p;
    document.querySelectorAll('#laySeg button').forEach(function (x) { x.classList.toggle('active', x.getAttribute('data-p') === p); });
    $('layCari').value = ''; setLayFilterOptions(); if (filt != null) $('layFilter').value = filt; renderLayanan();
  }
  document.querySelectorAll('#laySeg button').forEach(function (b) {
    b.addEventListener('click', function () { switchLayPanel(b.getAttribute('data-p')); });
  });
  $('layFilter').addEventListener('change', renderLayanan);
  $('layCari').addEventListener('input', function () { clearTimeout(S.layT); S.layT = setTimeout(renderLayanan, 250); });
  $('btnLayExport').addEventListener('click', exportLayanan);

  function splitPurna(d) { d.purnaRows = d.rows.filter(function (r) { return r.purna; }); d.rows = d.rows.filter(function (r) { return !r.purna; }); return d; }
  function loadLayanan() {
    loading(true);
    withToken('apiGetLayanan').then(function (d) { S.lay = splitPurna(d); setLayFilterOptions(); renderLayanan(); })
      .catch(function (e) { toast(e.message); }).finally(function () { loading(false); });
  }

  var LAY_FILTERS = {
    profil: [['', 'Semua pegawai'], ['kurang', 'Belum lengkap'], ['pendidikan', 'Pendidikan belum diisi'], ['tmt_gol', 'TMT golongan belum diisi'], ['tmt_kgb', 'TMT KGB belum diisi'], ['slks', 'Satyalancana belum dicatat'], ['jabatan', 'Data jabatan belum lengkap'], ['pribadi', 'Data pribadi belum lengkap'], ['konflik', '⚠ Data impor berubah (perlu ditinjau)']],
    pribadi: [['', 'Semua pegawai'], ['kurang', 'Belum lengkap'], ['alamat', 'Alamat belum diisi'], ['no_hp', 'Nomor HP belum diisi'], ['status_kawin', 'Status pernikahan belum diisi'], ['jml_anak', 'Jumlah anak belum diisi']],
    pensiun: [['12', 'TMT pensiun ≤ 12 bulan'], ['24', 'TMT pensiun ≤ 24 bulan'], ['60', 'TMT pensiun ≤ 5 tahun'], ['', 'Semua PNS']],
    jabatan: [['', 'Semua pegawai'], ['notmt', 'TMT jabatan belum diisi'], ['nokelas', 'Kelas jabatan belum diisi'], ['beda', 'Kelas berbeda dengan peta jabatan'], ['luar', 'Jabatan tidak ada di peta jabatan'], ['upd', 'Sudah dimutakhirkan']],
    kedudukan: [['', 'Semua pegawai'], ['Aktif', 'Aktif'], ['BKO di Tempat Lain', 'BKO di tempat lain'], ['Tugas Belajar', 'Tugas belajar (rincian di menu Tugas Belajar)'], ['lain', 'Kedudukan lain (dari data impor)'], ['purna', 'Purna tugas (tidak dihitung di dashboard)']],
    kgb: [['3', 'Jatuh tempo ≤ 3 bulan (termasuk terlewat)'], ['6', 'Jatuh tempo ≤ 6 bulan'], ['12', 'Jatuh tempo ≤ 12 bulan'], ['', 'Semua']],
    kp: [['ok', 'Memenuhi masa 4 tahun pada periode berikut'], ['nogol', 'TMT golongan belum diisi'], ['', 'Semua PNS']],
    slks: [['ok', 'Memenuhi syarat & belum menerima'], ['10', 'X tahun'], ['20', 'XX tahun'], ['30', 'XXX tahun'], ['', 'Semua PNS']],
    usulan: [['aktif', 'Usulan aktif (diajukan/diproses)'], ['', 'Semua usulan'], ['KGB', 'KGB'], ['KP', 'KP'], ['Satyalancana', 'Satyalancana'], ['Pensiun', 'Pensiun'], ['Selesai', 'Selesai'], ['Ditolak', 'Ditolak']]
  };
  var BULAN = ['Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni', 'Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember'];
  LAY_FILTERS.ultah = [['today', 'Hari ini'], ['week', '7 hari ke depan']].concat(BULAN.map(function (b, i) { return ['m' + (i + 1), 'Bulan ' + b]; }));
  function setLayFilterOptions() {
    var sel = clear($('layFilter'));
    LAY_FILTERS[S.layPanel].forEach(function (o) { sel.appendChild(h('option', { value: o[0], text: o[1] })); });
    if (S.layPanel === 'ultah') sel.value = 'm' + (new Date().getMonth() + 1);
  }
  /** Hari menuju ulang tahun berikutnya (0 = hari ini). */
  function ultahDays(u, today) {
    var y = today.getFullYear(), next = new Date(y, u.bulan - 1, u.tgl);
    if (u.bulan === 2 && u.tgl === 29 && next.getMonth() !== 1) next = new Date(y, 1, 28);
    if (next < today) next = new Date(y + 1, u.bulan - 1, u.tgl);
    return Math.round((next - today) / 86400000);
  }
  function isLengkap(r) { return r.lengkap.pendidikan && r.lengkap.tmt_gol && r.lengkap.tmt_kgb && r.lengkap.slks && r.lengkap.jabatan && r.lengkap.pribadi; }
  function roman(n) { return n === 10 ? 'X' : n === 20 ? 'XX' : 'XXX'; }

  function layRows() {
    var d = S.lay, f = $('layFilter').value, q = $('layCari').value.trim().toLowerCase(), P = S.layPanel;
    var match = function (r) { return !q || (r.nama + ' ' + r.nip).toLowerCase().indexOf(q) >= 0; };
    if (P === 'usulan') return d.usulan.filter(function (u) {
      if (q && (u.nama + ' ' + u.nip + ' ' + u.id).toLowerCase().indexOf(q) < 0) return false;
      if (f === 'aktif') return u.status === 'Diajukan' || u.status === 'Diproses';
      if (f === 'Selesai' || f === 'Ditolak') return u.status === f;
      if (f) return u.jenis === f;
      return true;
    });
    if (P === 'ultah') {
      var td = new Date(); td = new Date(td.getFullYear(), td.getMonth(), td.getDate());
      return d.ultah.filter(function (u) {
        if (q && u.nama.toLowerCase().indexOf(q) < 0) return false;
        u.days = ultahDays(u, td);
        if (f === 'today') return u.days === 0;
        if (f === 'week') return u.days <= 7;
        return 'm' + u.bulan === f;
      }).sort(function (a, b) { return f === 'week' ? a.days - b.days : a.tgl - b.tgl || a.nama.localeCompare(b.nama); });
    }
    var rows = d.rows.filter(match);
    if (P === 'profil') return rows.filter(function (r) { return !f || (f === 'konflik' ? r.konflik.length : f === 'kurang' ? !isLengkap(r) : !r.lengkap[f]); });
    if (P === 'pribadi') return rows.filter(function (r) { return !f || (f === 'kurang' ? !r.lengkap.pribadi : String(r[f] || '') === ''); });
    if (P === 'pensiun') return rows.filter(function (r) { return r.pensiunDays != null && (!f || r.pensiunDays <= Number(f) * 30.5); }).sort(function (a, b) { return a.pensiunDays - b.pensiunDays; });
    if (P === 'kedudukan' && f === 'purna') return (d.purnaRows || []).filter(match);
    if (P === 'kedudukan') return rows.filter(function (r) {
      if (!f) return true;
      if (f.indexOf('tb:') === 0) return r.kedBase === 'Tugas Belajar' && r.tubel_kategori === f.slice(3);
      if (f === 'tbakhir') return r.kedBase === 'Tugas Belajar' && r.tubelDays != null && r.tubelDays <= 92;
      if (f === 'lain') return ['Aktif', 'BKO di Tempat Lain', 'Tugas Belajar', ''].indexOf(r.kedBase) < 0;
      if (f === 'Aktif') return r.kedBase === 'Aktif' || !r.kedBase;
      return r.kedBase === f;
    }).sort(function (a, b) { return (a.kedBase === 'Aktif') - (b.kedBase === 'Aktif'); });
    if (P === 'jabatan') return rows.filter(function (r) {
      if (f === 'notmt') return !r.tmt_jabatan;
      if (f === 'nokelas') return !r.kelas_jabatan;
      if (f === 'beda') return r.kelasPeta && r.kelas_jabatan && r.kelasPeta !== r.kelas_jabatan;
      if (f === 'luar') return !r.kelasPeta;
      if (f === 'upd') return r.jabUpdated;
      return true;
    });
    if (P === 'kgb') return rows.filter(function (r) { return r.kgbNext && (!f || r.kgbDays <= Number(f) * 30.5); }).sort(function (a, b) { return a.kgbDays - b.kgbDays; });
    if (P === 'kp') return rows.filter(function (r) { return r.status === 'PNS' && (!f || (f === 'ok' ? r.kpEligible : !r.tmt_gol)); });
    if (P === 'slks') return rows.filter(function (r) { return r.status === 'PNS' && (!f || (f === 'ok' ? r.slksEligible.length : r.slksEligible.indexOf(Number(f)) >= 0)); });
    return rows;
  }

  function renderLayanan() {
    var d = S.lay; if (!d) return;
    $('layAsOf').textContent = 'Pemutakhiran kedudukan, jabatan, pendidikan, pensiun, KP, KGB, dan Satyalancana Karya Satya · dihitung per ' + d.asOf;
    var rows = d.rows;
    var tile = function (label, val, sub, cls) { return h('div', { class: 'kpi' }, h('div', { class: 'k-label', text: label }), h('div', { class: 'k-val', text: val }), h('div', { class: 'k-sub ' + (cls || ''), text: sub || '' })); };
    var lengkap = rows.filter(isLengkap).length;
    var kgb3 = rows.filter(function (r) { return r.kgbNext && r.kgbDays <= 92; }).length;
    var kgbLewat = rows.filter(function (r) { return r.kgbNext && r.kgbDays < 0; }).length;
    var kp = rows.filter(function (r) { return r.kpEligible; }).length;
    var sl = rows.filter(function (r) { return r.slksEligible.length; }).length;
    var aktif = d.usulan.filter(function (u) { return u.status === 'Diajukan' || u.status === 'Diproses'; }).length;
    append(clear($('layKpis')), [
      tile('Profil lengkap', lengkap + ' / ' + rows.length, rows.length ? Math.round(lengkap / rows.length * 100) + '% pegawai ASN' : ''),
      tile('KGB ≤ 3 bulan', fmt(kgb3), kgbLewat ? '⚠ ' + kgbLewat + ' sudah lewat jatuh tempo' : 'termasuk yang terlewat', kgbLewat ? 'status-warn' : ''),
      tile('KP periode ' + d.periodeKp, fmt(kp), 'masa 4 tahun dalam golongan'),
      tile('Satyalancana', fmt(sl), 'memenuhi masa kerja & belum menerima'),
      tile('Usulan aktif', fmt(aktif), 'diajukan / diproses'),
      (function () {
        var p12 = rows.filter(function (r) { return r.pensiunDays != null && r.pensiunDays >= 0 && r.pensiunDays <= 365; }).length;
        var lewat = rows.filter(function (r) { return r.pensiunDays != null && r.pensiunDays < 0; }).length;
        return tile('Pensiun ≤ 12 bulan', fmt(p12), lewat ? '⚠ ' + lewat + ' masih aktif melewati TMT pensiun' : 'PNS mencapai BUP', lewat ? 'status-warn' : '');
      })(),
      (function () {
        var tb = rows.filter(function (r) { return r.kedBase === 'Tugas Belajar'; }), bko = rows.filter(function (r) { return r.kedBase === 'BKO di Tempat Lain'; }).length;
        var akhir = tb.filter(function (r) { return r.tubelDays != null && r.tubelDays <= 92; }).length;
        return tile('Tugas belajar / BKO', tb.length + ' / ' + bko, akhir ? '⚠ ' + akhir + ' tubel berakhir ≤ 3 bln / lewat' : 'tidak aktif di unit', akhir ? 'status-warn' : '');
      })()
    ]);

    var nk = rows.filter(function (r) { return r.konflik.length; }).length;
    var al = clear($('layAlert')); show(al, nk > 0);
    if (nk) append(al, [h('span', { text: '⚠ ' + nk + ' pegawai: data impor terbaru berbeda dengan hasil pemutakhiran. ' }),
      h('button', { type: 'button', class: 'btn warn sm', text: 'Tinjau sekarang', onclick: function () { S.nomPreset = { nomTindak: 'konflik' }; openTab('nominatif'); } })]);
    var P = S.layPanel, list = layRows(), t = clear($('tblLay'));
    show($('btnLayExport'), P !== 'profil');
    var notes = {
      ultah: 'Seluruh pegawai (termasuk non-ASN) yang tanggal lahirnya tercatat. Unduhan Excel hanya memuat tanggal dan bulan (tanpa tahun lahir dan usia), sehingga aman dipakai untuk daftar ucapan.',
      pribadi: 'Data pribadi hanya terlihat oleh ADMIN dan PENGELOLA (tidak pernah oleh PIMPINAN). Setiap pemutakhiran dan ekspor tercatat di log audit.',
      pensiun: 'TMT pensiun = tanggal 1 bulan berikutnya setelah mencapai BUP. Siapkan berkas usulan pensiun jauh hari sesuai jadwal Biro SDM; usulan yang dibuat dapat dipantau di "Usulan & Status".',
      profil: 'Klik label kelengkapan untuk memutakhirkan bagian tersebut. Data hasil pemutakhiran disimpan terpisah dan diutamakan atas data impor, sehingga tetap ada walaupun data pegawai diimpor ulang.',
      kedudukan: 'Status kedudukan hasil pemutakhiran diutamakan atas data impor dan langsung dipakai di Dashboard (grafik & filter Kedudukan) serta daftar nama di Peta Jabatan. Rincian dan pemutakhiran tugas belajar ada di menu Tugas Belajar.',
      jabatan: 'Nama jabatan, kelas jabatan, dan TMT jabatan hasil pemutakhiran diutamakan atas data impor dan langsung dipakai di Dashboard & Peta Jabatan. Kelas peta = Kepmen 181/M/KEP/2026 beserta pembaruan formasi.',
      kgb: 'KGB berikutnya = TMT KGB terakhir + 2 tahun. Bila TMT KGB belum diisi, tanggal diperkirakan dari TMT CPNS (bertanda "perkiraan") — mutakhirkan agar akurat.',
      kp: 'KP reguler periode ' + d.periodeKp + ': PNS dengan masa dalam golongan ≥ 4 tahun. Belum memperhitungkan ijazah, SKP, atau batas golongan jabatan.',
      slks: 'Satyalancana Karya Satya X/XX/XXX tahun berdasarkan masa kerja sejak TMT CPNS. Pastikan pegawai tidak pernah dijatuhi hukuman disiplin sedang/berat.',
      usulan: 'Ubah status usulan sesuai proses di Biro SDM. Setiap perubahan tercatat di log audit.'
    };
    $('layNote').textContent = notes[P] + ' · ' + list.length + ' baris';
    var btn = function (text, fn, cls) { return h('button', { class: 'btn ' + (cls || 'ghost') + ' sm', type: 'button', text: text, onclick: fn }); };
    var head = function (cols) { append(t, h('thead', {}, h('tr', {}, cols.map(function (c) { return h('th', { text: c }); })))); };
    var body = h('tbody');
    var empty = function (n) { if (!list.length) body.appendChild(h('tr', {}, h('td', { colspan: n, class: 'muted', text: 'Tidak ada data yang sesuai filter.' }))); };

    if (P === 'profil') {
      head(['Nama', 'NIP', 'Gol.', 'Pendidikan', 'TMT Gol.', 'TMT KGB', 'Satyalancana', 'Kelengkapan (klik untuk memutakhirkan)']);
      empty(8);
      list.forEach(function (r) {
        var L = r.lengkap;
        var chip = function (label, ok, sec) { return h('button', { type: 'button', class: 'chip-btn ' + (ok ? 'y' : 'n'), text: (ok ? '✓ ' : '✗ ') + label, title: 'Mutakhirkan ' + SEC_LABEL[sec].toLowerCase(), onclick: function () { profilForm(r, sec); } }); };
        body.appendChild(h('tr', {}, h('td', {}, h('b', { text: r.nama }), h('div', { class: 'unit-split', text: r.jabatan })), h('td', { text: r.nip }), h('td', { text: r.golongan }),
          h('td', { text: r.pendidikan + (r.jurusan ? ' – ' + r.jurusan : '') }), h('td', { text: r.tmt_gol }), h('td', { text: r.tmt_kgb }),
          h('td', {}, [10, 20, 30].filter(function (n) { return r['slks' + n]; }).map(function (n) { return h('span', { class: 'slks-b', text: roman(n), title: r['slks' + n] }); })),
          h('td', {}, h('div', { class: 'chk' }, chip('Kedudukan', true, 'kedudukan'), chip('Jabatan', L.jabatan, 'jabatan'), chip('Pendidikan', L.pendidikan, 'pendidikan'),
            chip('Golongan', L.tmt_gol, 'kp'), chip('KGB', L.tmt_kgb, 'kgb'), chip('Satyalancana', L.slks, 'slks'), chip('Data pribadi', L.pribadi, 'pribadi')),
            r.konflik.length ? h('button', { type: 'button', class: 'btn warn sm', style: 'margin-top:6px', text: '⚠ Data impor berubah (' + r.konflik.length + ') · Tinjau', onclick: function () { reviewForm(r); } }) : null)));
      });
    } else if (P === 'kedudukan') {
      head(['Nama', 'NIP', 'Kedudukan', 'Keterangan', 'Jangka waktu', 'Nomor SK', '']);
      empty(7);
      list.forEach(function (r) {
        var ket = r.kedBase === 'BKO di Tempat Lain' ? r.bko_tempat : r.kedBase === 'Tugas Belajar' ? (r.tubel_kategori || 'kategori belum diisi') : '';
        var jw = null;
        if (r.kedBase === 'Tugas Belajar' && r.tubel_selesai) {
          var st = r.tubelDays < 0 ? h('span', { class: 'st kurang', text: '⚠ Berakhir ' + (-r.tubelDays) + ' hari lalu' }) : r.tubelDays <= 92 ? h('span', { class: 'st lebih', text: r.tubelDays + ' hari lagi' }) : h('span', { class: 'st pas', text: Math.round(r.tubelDays / 30.5) + ' bulan lagi' });
          jw = [h('div', { text: (r.tubel_mulai || '?') + ' s.d. ' + r.tubel_selesai }), st];
        }
        if (r.purna || r.kedBase === 'Purna Tugas') jw = h('div', { text: 'TMT purna ' + (r.tmt_purna || '—') });
        var badge = r.kedBase === 'Aktif' || !r.kedBase ? 'pas' : r.kedBase === 'Tugas Belajar' ? 'lebih' : 'kurang';
        body.appendChild(h('tr', {}, h('td', {}, h('b', { text: r.nama }), r.kedUpdated ? h('span', { class: 'upd-badge', text: 'dimutakhirkan' }) : null, h('div', { class: 'unit-split', text: r.jabatan })),
          h('td', { text: r.nip }), h('td', {}, h('span', { class: 'st ' + badge, text: r.kedBase || 'Aktif' })), h('td', { text: ket || '—' }),
          h('td', {}, jw || '—'), h('td', { text: (r.kedBase === 'Tugas Belajar' ? r.no_sk_tubel : r.kedBase === 'BKO di Tempat Lain' ? r.no_sk_bko : '') || '—' }),
          h('td', {}, btn('Mutakhirkan', function () { profilForm(r, 'kedudukan'); }, 'primary'))));
      });
    } else if (P === 'jabatan') {
      head(['Nama', 'NIP', 'Jenis', 'Nama jabatan', 'Kelas', 'TMT jabatan', 'No. SK jabatan', '']);
      empty(8);
      list.forEach(function (r) {
        var beda = r.kelasPeta && r.kelas_jabatan && r.kelasPeta !== r.kelas_jabatan;
        body.appendChild(h('tr', {}, h('td', {}, h('b', { text: r.nama }), r.jabUpdated ? h('span', { class: 'upd-badge', text: 'dimutakhirkan' }) : null), h('td', { text: r.nip }),
          h('td', { text: r.jenis_jabatan }), h('td', {}, r.jabatan, r.kelasPeta ? null : h('div', { class: 'unit-split', text: 'tidak ada di peta jabatan' })),
          h('td', {}, h('b', { text: r.kelas_jabatan || '—' }), beda ? h('div', { class: 'unit-split status-warn', text: 'peta: ' + r.kelasPeta }) : null),
          h('td', { text: r.tmt_jabatan || '—' }), h('td', { text: r.no_sk_jabatan || '—' }),
          h('td', {}, btn('Mutakhirkan', function () { profilForm(r, 'jabatan'); }, 'primary'))));
      });
    } else if (P === 'ultah') {
      head(['Tanggal', 'Nama', 'Jabatan', 'Unit kerja', 'Usia ke-', '']);
      empty(6);
      var yNow = new Date().getFullYear();
      list.forEach(function (u) {
        var f0 = $('layFilter').value, nextY = new Date(Date.now() + u.days * 86400000).getFullYear();
        var ke = (u.bulan === new Date().getMonth() + 1 && f0 !== 'week' ? yNow : nextY) - u.thn; // usia pada ulang tahun terdekat (bulan berjalan: tahun ini)
        var badge = u.days === 0 ? h('span', { class: 'st lebih', text: '🎂 Hari ini' }) : u.days <= 7 ? h('span', { class: 'st pas', text: u.days + ' hari lagi' }) : null;
        body.appendChild(h('tr', { class: u.days === 0 ? 'row-hl' : '' }, h('td', {}, h('b', { text: u.tgl + ' ' + BULAN[u.bulan - 1] })),
          h('td', {}, h('b', { text: u.nama }), u.status && ['PNS', 'CPNS', 'PPPK'].indexOf(u.status) < 0 ? h('div', { class: 'unit-split', text: u.status }) : null),
          h('td', { text: u.jabatan || '—' }), h('td', { class: 'wraptxt', text: u.unit || '—' }), h('td', { text: String(ke) }), h('td', {}, badge)));
      });
    } else if (P === 'pribadi') {
      head(['Nama', 'NIP', 'Tanggal lahir', 'Alamat', 'Nomor HP', 'Status pernikahan', 'Jumlah anak', '']);
      empty(8);
      list.forEach(function (r) {
        var dash = function (v) { return v === '' || v == null ? '—' : String(v); };
        body.appendChild(h('tr', {}, h('td', {}, h('b', { text: r.nama }), r.upd.some(function (f) { return ['tgl_lahir', 'alamat', 'no_hp', 'status_kawin', 'jml_anak'].indexOf(f) >= 0; }) ? h('span', { class: 'upd-badge', text: 'dimutakhirkan' }) : null),
          h('td', { text: r.nip }), h('td', {}, dash(r.tgl_lahir), r.usia != null ? h('div', { class: 'unit-split', text: r.usia + ' tahun' }) : null),
          h('td', { class: 'wraptxt', text: dash(r.alamat) }), h('td', { text: dash(r.no_hp) }), h('td', { text: dash(r.status_kawin) }), h('td', { text: dash(r.jml_anak) }),
          h('td', {}, btn('Mutakhirkan', function () { profilForm(r, 'pribadi'); }, 'primary'))));
      });
    } else if (P === 'pensiun') {
      head(['Nama', 'NIP', 'Gol.', 'Usia', 'BUP', 'TMT pensiun', 'Sisa waktu', '']);
      empty(8);
      list.forEach(function (r) {
        var dd = r.pensiunDays;
        var st = dd < 0 ? h('span', { class: 'st kurang', text: '⚠ Lewat TMT ' + (-dd) + ' hari — periksa status/BUP' }) : dd <= 365 ? h('span', { class: 'st lebih', text: (dd <= 92 ? dd + ' hari' : Math.round(dd / 30.5) + ' bulan') + ' lagi' }) : h('span', { class: 'st pas', text: (dd / 365.25).toFixed(1).replace('.', ',') + ' tahun lagi' });
        body.appendChild(h('tr', {}, h('td', {}, h('b', { text: r.nama }), h('div', { class: 'unit-split', text: r.jabatan })), h('td', { text: r.nip }), h('td', { text: r.golongan }),
          h('td', { text: r.usia != null ? r.usia + ' th' : '—' }), h('td', { text: r.bup ? r.bup + ' th' : '—' }), h('td', { text: r.tmtPensiun }), h('td', {}, st),
          h('td', {}, btn('Usulkan', function () { usulkan(r, 'Pensiun', 'Pensiun BUP ' + r.bup + ' tahun', r.tmtPensiun); }))));
      });
    } else if (P === 'kgb') {
      head(['Nama', 'NIP', 'Gol.', 'TMT KGB terakhir', 'KGB berikutnya', 'Sisa waktu', '']);
      empty(7);
      list.forEach(function (r) {
        var st = r.kgbDays < 0 ? h('span', { class: 'st kurang', text: '⚠ Lewat ' + (-r.kgbDays) + ' hari' }) : r.kgbDays <= 92 ? h('span', { class: 'st lebih', text: r.kgbDays + ' hari lagi' }) : h('span', { class: 'st pas', text: Math.round(r.kgbDays / 30.5) + ' bulan lagi' });
        body.appendChild(h('tr', {}, h('td', {}, h('b', { text: r.nama })), h('td', { text: r.nip }), h('td', { text: r.golongan }), h('td', { text: r.tmt_kgb || '—' }),
          h('td', {}, r.kgbNext, r.kgbEst ? h('span', { class: 'upd-badge', text: 'perkiraan' }) : null), h('td', {}, st),
          h('td', {}, h('div', { class: 'row' }, btn('Usulkan', function () { usulkan(r, 'KGB', 'KGB ' + r.golongan, r.kgbNext); }), btn('Mutakhirkan', function () { profilForm(r, 'kgb'); })))));
      });
    } else if (P === 'kp') {
      head(['Nama', 'NIP', 'Gol. sekarang', 'Naik ke', 'TMT Gol.', 'Pendidikan', 'Masa kerja', '']);
      empty(8);
      list.forEach(function (r) {
        body.appendChild(h('tr', {}, h('td', {}, h('b', { text: r.nama }), h('div', { class: 'unit-split', text: r.jabatan })), h('td', { text: r.nip }), h('td', { text: r.golongan }),
          h('td', {}, r.kpEligible ? h('b', { text: r.kpNaikKe }) : h('span', { class: 'muted', text: r.tmt_gol ? 'belum 4 th' : 'TMT gol. kosong' })),
          h('td', { text: r.tmt_gol || '—' }), h('td', { text: r.pendidikan }), h('td', { text: r.masaKerja }),
          h('td', {}, h('div', { class: 'row' }, r.kpEligible ? btn('Usulkan', function () { usulkan(r, 'KP', r.golongan + ' → ' + r.kpNaikKe, d.periodeKp); }) : null, btn('Mutakhirkan', function () { profilForm(r, 'kp'); })))));
      });
    } else if (P === 'slks') {
      head(['Nama', 'NIP', 'Masa kerja', 'Memenuhi syarat', 'Sudah diterima', 'Berikutnya', '']);
      empty(7);
      list.forEach(function (r) {
        body.appendChild(h('tr', {}, h('td', {}, h('b', { text: r.nama })), h('td', { text: r.nip }), h('td', { text: r.masaKerja }),
          h('td', {}, r.slksEligible.map(function (n) { return h('span', { class: 'slks-b', text: roman(n) + ' tahun' }); })),
          h('td', {}, [10, 20, 30].filter(function (n) { return r['slks' + n]; }).map(function (n) { return h('span', { class: 'chk' }, h('span', { class: 'y', text: roman(n) + ': ' + r['slks' + n] })); })),
          h('td', { text: r.slksUpcoming ? roman(r.slksUpcoming.level) + ' tahun pada ' + r.slksUpcoming.tanggal : '—' }),
          h('td', {}, h('div', { class: 'row' }, r.slksEligible.length ? btn('Usulkan', function () { var lv = r.slksEligible[r.slksEligible.length - 1]; usulkan(r, 'Satyalancana', 'Satyalancana Karya Satya ' + roman(lv) + ' tahun', String(new Date().getFullYear())); }) : null,
            btn('Catat penerimaan', function () { profilForm(r, 'slks'); })))));
      });
    } else {
      head(['ID', 'Jenis', 'Nama', 'NIP', 'Detail', 'Target', 'Status', 'Catatan', 'Riwayat']);
      empty(9);
      list.forEach(function (u) {
        var sel = h('select', {}, d.statusList.map(function (x) { return h('option', { value: x, text: x }); }));
        sel.value = u.status;
        sel.addEventListener('change', function () {
          var note = h('input', { value: u.catatan, maxlength: 200, placeholder: 'mis. nomor SK / alasan' });
          var prev = u.status;
          openModal([h('h3', { text: 'Ubah status usulan ' + u.id }), h('p', { text: u.jenis + ' · ' + u.nama + ' → ' + sel.value }), h('label', {}, 'Catatan', note),
            h('div', { class: 'row end' }, h('button', { class: 'btn ghost', text: 'Batal', onclick: function () { sel.value = prev; closeModal(); } }),
              h('button', { class: 'btn primary', text: 'Simpan', onclick: function () {
                loading(true);
                withToken('apiUpdateUsulan', u.id, sel.value, note.value).then(function () { closeModal(); toast('Status usulan diperbarui.'); laySaved(); })
                  .catch(function (e) { toast(e.message); sel.value = prev; }).finally(function () { loading(false); });
              } }))]);
        });
        var cls = u.status === 'Selesai' ? 'pas' : u.status === 'Ditolak' ? 'kurang' : 'lebih';
        body.appendChild(h('tr', {}, h('td', { text: u.id }), h('td', {}, h('span', { class: 'st ' + cls, text: u.jenis })), h('td', {}, h('b', { text: u.nama })), h('td', { text: u.nip }),
          h('td', { text: u.detail }), h('td', { text: u.target }), h('td', {}, sel), h('td', { text: u.catatan }),
          h('td', { class: 'unit-split', text: 'Dibuat ' + u.dibuat + ' (' + u.dibuat_oleh + ')' + (u.diubah ? ' · diubah ' + u.diubah + ' (' + u.diubah_oleh + ')' : '') })));
      });
    }
    t.appendChild(body);
  }

  function usulkan(r, jenis, detail, target) {
    confirmModal('Buat usulan ' + jenis, [h('p', { text: r.nama + ' · ' + detail + (target ? ' · target ' + target : '') }),
      h('p', { class: 'hint', text: 'Usulan tercatat dengan status "Diajukan" dan bisa dipantau di menu Usulan & Status.' })], 'Buat usulan', function () {
      loading(true);
      withToken('apiCreateUsulan', r.id, jenis, detail, target).then(function (uid) { toast('Usulan ' + uid + ' dibuat.'); laySaved(r.id); })
        .catch(function (e) { toast(e.message); }).finally(function () { loading(false); });
    });
  }

  var SEC_LABEL = { kedudukan: 'Status kedudukan', jabatan: 'Jabatan', pendidikan: 'Pendidikan terakhir', kp: 'Pangkat / golongan (KP)', kgb: 'Kenaikan gaji berkala (KGB)', slks: 'Satyalancana Karya Satya', pribadi: 'Data pribadi' };
  /** Form pemutakhiran per bagian. Hanya kolom bagian yang dibuka yang dikirim & disimpan. */
  function profilForm(r, secs) {
    secs = [].concat(secs || ['pendidikan']);
    var inp = function (v, o) { return h('input', Object.assign({ value: v || '' }, o || {})); };
    var full = { style: 'grid-column:1/-1' };
    var parts = [], collectors = [], focusEl = null;
    var sel = function (opts, val, first) { var x = h('select', {}, first ? h('option', { value: '', text: first }) : null, opts.map(function (o) { return h('option', { value: o, text: o }); })); x.value = val || ''; return x; };

    if (secs.indexOf('kedudukan') >= 0) {
      var ked = h('select', {}, h('option', { value: '', text: 'Ikuti data impor' + (r.kedudukan && !r.kedUpdated ? ' (' + r.kedudukan + ')' : '') }),
        ['Aktif', 'BKO di Tempat Lain', 'Tugas Belajar', 'Purna Tugas'].map(function (x) { return h('option', { value: x, text: x }); }));
      ked.value = r.kedUpdated ? r.kedBase : '';
      var tkat = sel(['Meninggalkan tugas', 'Tidak meninggalkan tugas'], r.tubel_kategori, '— pilih —');
      var fk = { bko_tempat: inp(r.bko_tempat, { maxlength: 150, placeholder: 'unit / instansi tempat BKO' }), no_sk_bko: inp(r.no_sk_bko, { maxlength: 80 }),
        tubel_mulai: inp(r.tubel_mulai, { type: 'date' }), tubel_selesai: inp(r.tubel_selesai, { type: 'date' }), no_sk_tubel: inp(r.no_sk_tubel, { maxlength: 80 }),
        tmt_purna: inp(r.tmt_purna || r.tmtPensiunIso, { type: 'date' }) };
      var purnaBox = h('div', { class: 'form-2 sub', style: 'grid-column:1/-1' }, h('label', full, 'TMT purna tugas (pensiun)', fk.tmt_purna),
        h('div', { class: 'hint', style: 'grid-column:1/-1', text: 'Mulai TMT ini pegawai tidak lagi dihitung di Dashboard, Peta Jabatan, Layanan, dan Tim Kerja. Dapat dikembalikan dengan memilih kedudukan lain.' }));
      var bkoBox = h('div', { class: 'form-2 sub', style: 'grid-column:1/-1' }, h('label', full, 'Ditugaskan (BKO) di', fk.bko_tempat), h('label', full, 'Nomor SK / surat BKO', fk.no_sk_bko));
      var tbBox = h('div', { class: 'form-2 sub', style: 'grid-column:1/-1' }, h('label', full, 'Kategori tugas belajar', tkat),
        h('label', {}, 'Mulai', fk.tubel_mulai), h('label', {}, 'Selesai', fk.tubel_selesai), h('label', full, 'Nomor SK tugas belajar', fk.no_sk_tubel));
      var syncKed = function () { show(bkoBox, ked.value === 'BKO di Tempat Lain'); show(tbBox, ked.value === 'Tugas Belajar'); show(purnaBox, ked.value === 'Purna Tugas'); };
      ked.addEventListener('change', syncKed); syncKed();
      parts.push(h('h4', { text: SEC_LABEL.kedudukan }), h('label', full, 'Kedudukan', ked), bkoBox, tbBox, purnaBox);
      collectors.push(function (d) { d.kedudukan = ked.value; d.tubel_kategori = tkat.value; Object.keys(fk).forEach(function (k) { d[k] = fk[k].value.trim(); }); });
      focusEl = focusEl || ked;
    }
    if (secs.indexOf('pribadi') >= 0) {
      var fpr = { tgl_lahir: inp(r.tgl_lahir, { type: 'date' }), alamat: h('textarea', { maxlength: 200, rows: 2 }),
        no_hp: inp(r.hpMasked ? '' : r.no_hp, { maxlength: 20, inputmode: 'tel', placeholder: r.hpMasked ? 'Tersimpan: ' + r.no_hp + ' — isi untuk mengganti' : 'mis. 081234567890' }),
        jml_anak: inp(r.jml_anak, { type: 'number', min: 0, max: 20, inputmode: 'numeric' }) };
      fpr.alamat.value = r.alamat || '';
      var kawin = sel(['Belum kawin', 'Kawin', 'Cerai hidup', 'Cerai mati'], r.status_kawin, '— pilih —');
      parts.push(h('h4', { text: SEC_LABEL.pribadi }), h('label', {}, 'Tanggal lahir', fpr.tgl_lahir), h('label', {}, 'Nomor HP', fpr.no_hp),
        h('label', full, 'Alamat', fpr.alamat), h('label', {}, 'Status pernikahan', kawin), h('label', {}, 'Jumlah anak', fpr.jml_anak),
        h('div', { class: 'hint', style: 'grid-column:1/-1', text: 'Tanggal lahir memengaruhi perhitungan BUP dan TMT pensiun.' }));
      collectors.push(function (d) {
        d.tgl_lahir = fpr.tgl_lahir.value.trim(); d.alamat = fpr.alamat.value.trim(); d.status_kawin = kawin.value; d.jml_anak = fpr.jml_anak.value.trim();
        if (!r.hpMasked || fpr.no_hp.value.trim()) d.no_hp = fpr.no_hp.value.trim(); // nomor disamarkan & tidak diisi: tetap
      });
      focusEl = focusEl || fpr.tgl_lahir;
    }
    if (secs.indexOf('jabatan') >= 0) {
      var jl = (S.lay && S.lay.jabatanList) || [];
      var kelasOf = function (n) { var k = String(n || '').trim().toLowerCase(); for (var i = 0; i < jl.length; i++) if (jl[i].nama.toLowerCase() === k) return jl[i].peta ? jl[i].kelas : ''; return ''; };
      var dlId = 'jabList' + Date.now();
      var dl = h('datalist', { id: dlId }, jl.map(function (j) { return h('option', { value: j.nama, label: j.peta ? 'peta jabatan · kelas ' + j.kelas : 'di luar peta jabatan' }); }));
      var fj = { jabatan: inp(r.jabatan, { maxlength: 150, list: dlId, placeholder: 'ketik untuk memilih dari peta jabatan' }),
        kelas_jabatan: inp(r.kelas_jabatan, { type: 'number', min: 1, max: 17, inputmode: 'numeric' }),
        tmt_jabatan: inp(r.tmt_jabatan, { type: 'date' }), no_sk_jabatan: inp(r.no_sk_jabatan, { maxlength: 80 }) };
      var jabHint = h('div', { class: 'hint', style: 'grid-column:1/-1;margin-top:-6px' });
      var cekKelas = function () {
        var kp = kelasOf(fj.jabatan.value), kv = fj.kelas_jabatan.value.trim();
        jabHint.className = 'hint' + (kp && kv && kp !== kv ? ' status-warn' : '');
        jabHint.textContent = kp ? (kv && kp !== kv ? '⚠ Kelas di peta jabatan untuk jabatan ini adalah ' + kp + '. Pastikan sesuai SK terbaru.' : 'Kelas sesuai peta jabatan: ' + kp + '.') : (fj.jabatan.value.trim() ? 'Jabatan ini tidak ada di peta jabatan (Kepmen 181/M/KEP/2026).' : '');
      };
      fj.jabatan.addEventListener('change', function () { var kp = kelasOf(fj.jabatan.value); if (kp) fj.kelas_jabatan.value = kp; cekKelas(); });
      fj.kelas_jabatan.addEventListener('input', cekKelas); cekKelas();
      parts.push(dl, h('h4', { text: SEC_LABEL.jabatan }), h('label', full, 'Nama jabatan', fj.jabatan), h('label', {}, 'Kelas jabatan', fj.kelas_jabatan), h('label', {}, 'TMT jabatan', fj.tmt_jabatan), jabHint,
        h('label', full, 'Nomor SK jabatan / pelantikan', fj.no_sk_jabatan));
      collectors.push(function (d) {
        Object.keys(fj).forEach(function (k) { d[k] = fj[k].value.trim(); });
        if (d.jabatan === r.jabatan && !r.jabUpdated) d.jabatan = ''; // tidak diubah: tetap ikuti data impor
      });
      focusEl = focusEl || fj.jabatan;
    }
    if (secs.indexOf('pendidikan') >= 0) {
      var pend = sel(['SD', 'SMP', 'SMA', 'D1', 'D2', 'D3', 'D4', 'S1', 'S2', 'S3'], r.pendidikan, '— pilih —');
      var fp = { jurusan: inp(r.jurusan, { maxlength: 100 }), tahun_lulus: inp(r.tahun_lulus, { inputmode: 'numeric', maxlength: 4, placeholder: 'mis. 2019' }) };
      parts.push(h('h4', { text: SEC_LABEL.pendidikan }), h('label', {}, 'Jenjang', pend), h('label', {}, 'Tahun lulus', fp.tahun_lulus), h('label', full, 'Jurusan / program studi', fp.jurusan));
      collectors.push(function (d) { d.pendidikan = pend.value; d.jurusan = fp.jurusan.value.trim(); d.tahun_lulus = fp.tahun_lulus.value.trim(); });
      focusEl = focusEl || pend;
    }
    if (secs.indexOf('kp') >= 0) {
      var fg = { golongan: inp(r.golongan, { maxlength: 12, placeholder: 'mis. III/b' }), tmt_gol: inp(r.tmt_gol, { type: 'date' }), no_sk_kp: inp(r.no_sk_kp, { maxlength: 80 }) };
      parts.push(h('h4', { text: SEC_LABEL.kp }), h('label', {}, 'Golongan', fg.golongan), h('label', {}, 'TMT golongan', fg.tmt_gol), h('label', full, 'Nomor SK KP terakhir', fg.no_sk_kp));
      collectors.push(function (d) { Object.keys(fg).forEach(function (k) { d[k] = fg[k].value.trim(); }); });
      focusEl = focusEl || fg.golongan;
    }
    if (secs.indexOf('kgb') >= 0) {
      var fb = { tmt_kgb: inp(r.tmt_kgb, { type: 'date' }), no_sk_kgb: inp(r.no_sk_kgb, { maxlength: 80 }) };
      parts.push(h('h4', { text: SEC_LABEL.kgb }), h('label', {}, 'TMT KGB terakhir', fb.tmt_kgb), h('label', {}, 'Nomor SK KGB', fb.no_sk_kgb));
      collectors.push(function (d) { Object.keys(fb).forEach(function (k) { d[k] = fb[k].value.trim(); }); });
      focusEl = focusEl || fb.tmt_kgb;
    }
    if (secs.indexOf('slks') >= 0) {
      var fs = {}; [10, 20, 30].forEach(function (n) { fs['slks' + n] = inp(r['slks' + n], { maxlength: 60, placeholder: 'No. Keppres / tahun' }); });
      parts.push(h('h4', { text: SEC_LABEL.slks + ' (isi bila sudah menerima)' }), h('label', {}, 'X tahun', fs.slks10), h('label', {}, 'XX tahun', fs.slks20), h('label', {}, 'XXX tahun', fs.slks30));
      collectors.push(function (d) { Object.keys(fs).forEach(function (k) { d[k] = fs[k].value.trim(); }); });
      focusEl = focusEl || fs.slks10;
    }
    var err = h('div', { class: 'msg err hidden' });
    openModal([h('h3', { text: 'Pemutakhiran · ' + secs.map(function (k) { return SEC_LABEL[k]; }).join(', ') }), h('p', { class: 'hint', text: r.nama + ' · ' + r.nip + ' · ' + r.jabatan }),
      h('div', { class: 'form-2' }, parts), err,
      h('div', { class: 'row end' }, h('button', { class: 'btn ghost', text: 'Batal', onclick: closeModal }),
        h('button', { class: 'btn primary', text: 'Simpan', onclick: function () {
          var data = {}; collectors.forEach(function (fn) { fn(data); });
          loading(true);
          withToken('apiSaveProfil', r.id, data).then(function () { closeModal(); toast('Data ' + r.nama + ' dimutakhirkan.'); laySaved(r.id); })
            .catch(function (e) { msg(err, e.message, 'err'); }).finally(function () { loading(false); });
        } }))]);
    $('modalCard').classList.toggle('wide', secs.length > 1 || ['kedudukan', 'jabatan', 'pribadi'].indexOf(secs[0]) >= 0);
    if (focusEl) focusEl.focus();
  }

  /** Tinjau kolom yang data impornya berubah setelah dimutakhirkan. */
  function reviewForm(r) {
    var checks = {};
    var t = h('table', { class: 'tbl' }, h('thead', {}, h('tr', {}, ['', 'Kolom', 'Hasil pemutakhiran (dipakai sekarang)', 'Data impor terbaru'].map(function (c) { return h('th', { text: c }); }))),
      h('tbody', {}, r.konflik.map(function (k) {
        checks[k.f] = h('input', { type: 'checkbox' });
        return h('tr', {}, h('td', {}, checks[k.f]), h('td', { text: k.label }), h('td', {}, h('b', { text: k.profil })), h('td', { text: k.impor }));
      })));
    var err = h('div', { class: 'msg err hidden' });
    var run = function (action) {
      var fields = Object.keys(checks).filter(function (f) { return checks[f].checked; });
      if (action === 'kembalikan' && !fields.length) return msg(err, 'Centang kolom yang ingin dikembalikan ke data impor.', 'err');
      loading(true);
      withToken('apiReviewProfil', r.id, action, fields).then(function () {
        closeModal(); toast(action === 'kembalikan' ? fields.length + ' kolom dikembalikan ke data impor.' : 'Tetap memakai hasil pemutakhiran.'); laySaved(r.id);
      }).catch(function (e) { msg(err, e.message, 'err'); }).finally(function () { loading(false); });
    };
    openModal([h('h3', { text: 'Data impor berubah setelah dimutakhirkan' }), h('p', { class: 'hint', text: r.nama + ' · ' + r.nip }),
      h('p', { text: 'File impor terbaru memuat nilai yang berbeda dari hasil pemutakhiran. Bila data impor sudah benar (mis. sudah diperbarui di SIASN), kembalikan kolomnya ke data impor.' }),
      h('div', { class: 'tbl-wrap' }, t), err,
      h('div', { class: 'row end' }, h('button', { class: 'btn ghost', text: 'Batal', onclick: closeModal }),
        h('button', { class: 'btn ghost', text: 'Tetap pakai hasil pemutakhiran', onclick: function () { run('tetap'); } }),
        h('button', { class: 'btn primary', text: 'Kembalikan yang dicentang ke data impor', onclick: function () { run('kembalikan'); } }))]);
    $('modalCard').classList.add('wide');
  }

  /* ===== EKSPOR NOMINATIF (data impor + hasil pemutakhiran) ===== */
  function nomKolom() {
    var ked = function (r) { return r.kedBase || r.kedudukan || 'Aktif'; };
    var sk = function (r) { return r.kedBase === 'Tugas Belajar' ? r.no_sk_tubel : r.kedBase === 'BKO di Tempat Lain' ? r.no_sk_bko : ''; };
    return [
      { id: 'identitas', label: 'Identitas', fixed: true, cols: [['Nama', 'nama'], ['NIP', 'nip'], ['Status', 'status'], ['L/P', 'jk'], ['Unit kerja', 'unit']] },
      { id: 'pribadi', label: 'Data pribadi', cols: [['Tanggal lahir', 'tgl_lahir', 'tgl_lahir'], ['Alamat', 'alamat', 'alamat'], ['Nomor HP', 'no_hp', 'no_hp'], ['Status pernikahan', 'status_kawin', 'status_kawin'], ['Jumlah anak', 'jml_anak', 'jml_anak']] },
      { id: 'kedudukan', label: 'Status kedudukan', cols: [['Kedudukan', ked, 'kedudukan'],
        ['Keterangan', function (r) { return r.kedBase === 'BKO di Tempat Lain' ? 'BKO di ' + r.bko_tempat : r.kedBase === 'Tugas Belajar' ? (r.tubel_kategori || '') : ''; }, 'kedudukan'],
        ['Jangka waktu tubel', function (r) { return r.kedBase === 'Tugas Belajar' && r.tubel_mulai ? r.tubel_mulai + ' s.d. ' + r.tubel_selesai : ''; }, 'tubel_mulai'],
        ['No. SK tubel/BKO', sk, 'kedudukan']] },
      { id: 'jabatan', label: 'Jabatan', cols: [['Jenis jabatan', 'jenis_jabatan', 'jabatan'], ['Jabatan', 'jabatan', 'jabatan'], ['Kelas', 'kelas_jabatan', 'kelas_jabatan'], ['TMT jabatan', 'tmt_jabatan', 'tmt_jabatan'], ['No. SK jabatan', 'no_sk_jabatan', 'no_sk_jabatan']] },
      { id: 'pendidikan', label: 'Pendidikan', cols: [['Pendidikan', 'pendidikan', 'pendidikan'], ['Jurusan', 'jurusan', 'jurusan'], ['Tahun lulus', 'tahun_lulus', 'tahun_lulus']] },
      { id: 'kp', label: 'Pangkat / KP', cols: [['Golongan', 'golongan', 'golongan'], ['TMT golongan', 'tmt_gol', 'tmt_gol'], ['No. SK KP', 'no_sk_kp', 'no_sk_kp'],
        ['KP berikutnya', function (r) { return r.kpEligible ? r.kpNaikKe + ' (' + r.kpPeriode + ')' : ''; }]] },
      { id: 'kgb', label: 'KGB', cols: [['TMT KGB terakhir', 'tmt_kgb', 'tmt_kgb'], ['No. SK KGB', 'no_sk_kgb', 'no_sk_kgb'], ['KGB berikutnya', function (r) { return r.kgbNext ? r.kgbNext + (r.kgbEst ? ' (perkiraan)' : '') : ''; }]] },
      { id: 'slks', label: 'Satyalancana', cols: [['SLKS X th', 'slks10', 'slks10'], ['SLKS XX th', 'slks20', 'slks20'], ['SLKS XXX th', 'slks30', 'slks30'],
        ['Memenuhi syarat', function (r) { return (r.slksEligible || []).map(function (n) { return roman(n); }).join(', '); }]] },
      { id: 'pensiun', label: 'Masa kerja & pensiun', cols: [['TMT CPNS', 'tmt_cpns'], ['Masa kerja', 'masaKerja'], ['Usia', 'usia'], ['BUP', 'bup'], ['TMT pensiun', 'tmtPensiun']] },
      { id: 'sumber', label: 'Keterangan pemutakhiran', cols: [['Sumber data', function (r) { return r.upd.length ? 'Pemutakhiran (' + r.upd.length + ' kolom)' : 'Data impor'; }], ['Dimutakhirkan oleh', 'diubah']] }
    ];
  }

  function nominatifForm() {
    var d = S.lay, P = S.layPanel, groups = nomKolom();
    var panelRows = P === 'usulan' ? null : layRows();
    var panelName = (document.querySelector('#laySeg button.active') || {}).textContent || '';
    var fName = $('layFilter').selectedOptions[0] ? $('layFilter').selectedOptions[0].text : '';
    var radio = function (name, val, text, checked, disabled) {
      return h('label', { class: 'opt' }, h('input', { type: 'radio', name: name, value: val, checked: checked || null, disabled: disabled || null }), ' ' + text);
    };
    var defaults = { pribadi: 1, kedudukan: 1, jabatan: 1, pendidikan: 1, kp: 1 };
    var checks = {};
    var gbox = h('div', { class: 'opt-grid' }, groups.map(function (g) {
      checks[g.id] = h('input', { type: 'checkbox', checked: g.fixed || defaults[g.id] ? true : null, disabled: g.fixed || null });
      return h('label', { class: 'opt' }, checks[g.id], ' ' + g.label);
    }));
    var err = h('div', { class: 'msg err hidden' });
    var val = function (name) { var x = document.querySelector('#modalCard input[name="' + name + '"]:checked'); return x ? x.value : ''; };
    openModal([h('h3', { text: 'Ekspor data nominatif' }),
      h('p', { class: 'hint', text: 'Berisi data impor yang sudah digabung dengan hasil pemutakhiran (hasil pemutakhiran diutamakan). Pada PDF, nilai hasil pemutakhiran ditandai *.' }),
      h('h4', { text: 'Cakupan pegawai' }),
      h('div', { class: 'opt-col' }, radio('nomScope', 'all', 'Semua pegawai ASN (' + fmt(d.rows.length) + ' orang)', true),
        radio('nomScope', 'panel', panelRows ? 'Sesuai panel "' + panelName + '" · ' + fName + ' (' + fmt(panelRows.length) + ' orang)' : 'Sesuai panel aktif (tidak tersedia untuk panel Usulan)', false, !panelRows),
        radio('nomScope', 'upd', 'Hanya pegawai yang sudah dimutakhirkan (' + fmt(d.rows.filter(function (r) { return r.upd.length; }).length) + ' orang)')),
      h('h4', { text: 'Kelompok kolom' }), gbox,
      h('h4', { text: 'Urutan' }),
      h('div', { class: 'opt-col row' }, radio('nomSort', 'nama', 'Nama', true), radio('nomSort', 'gol', 'Golongan tertinggi'), radio('nomSort', 'kelas', 'Kelas jabatan tertinggi')),
      h('h4', { text: 'Format' }),
      h('div', { class: 'opt-col row' }, radio('nomFmt', 'xlsx', 'Excel (.xlsx)', true), radio('nomFmt', 'pdf', 'PDF (cetak, A4 mendatar)')),
      err,
      h('div', { class: 'row end' }, h('button', { class: 'btn ghost', text: 'Batal', onclick: closeModal }),
        h('button', { class: 'btn primary', text: 'Ekspor', onclick: function () {
          var scope = val('nomScope'), sort = val('nomSort'), format = val('nomFmt');
          var list = scope === 'panel' ? panelRows.slice() : scope === 'upd' ? d.rows.filter(function (r) { return r.upd.length; }) : d.rows.slice();
          if (!list.length) return msg(err, 'Tidak ada pegawai pada cakupan ini.', 'err');
          var GOLS = ['I/a', 'I/b', 'I/c', 'I/d', 'II/a', 'II/b', 'II/c', 'II/d', 'III/a', 'III/b', 'III/c', 'III/d', 'IV/a', 'IV/b', 'IV/c', 'IV/d', 'IV/e'];
          list.sort(function (a, b) {
            if (sort === 'gol') return GOLS.indexOf(b.golongan) - GOLS.indexOf(a.golongan) || a.nama.localeCompare(b.nama);
            if (sort === 'kelas') return (Number(b.kelas_jabatan) || 0) - (Number(a.kelas_jabatan) || 0) || a.nama.localeCompare(b.nama);
            return a.nama.localeCompare(b.nama);
          });
          var sel = groups.filter(function (g) { return checks[g.id].checked; });
          var scopeText = scope === 'panel' ? panelName + ' · ' + fName : scope === 'upd' ? 'Pegawai yang sudah dimutakhirkan' : 'Semua pegawai ASN';
          closeModal();
          exportNominatif(list, sel, format, scopeText);
        } }))]);
    $('modalCard').classList.add('wide');
  }

  function exportNominatif(list, groups, format, scopeText) {
    var cols = [];
    groups.forEach(function (g) { g.cols.forEach(function (c) { cols.push({ group: g.label, label: c[0], get: c[1], field: c[2] }); }); });
    var cell = function (r, c) { var v = typeof c.get === 'function' ? c.get(r) : r[c.get]; return v == null ? '' : v; };
    var marked = function (r, c) { return c.field && r.upd.indexOf(c.field) >= 0 && cell(r, c) !== ''; };
    var info = { names: true, filter: 'Nominatif ' + format.toUpperCase() + ' · ' + scopeText + ' · ' + list.length + ' pegawai · ' + groups.map(function (g) { return g.label; }).join(', ') };
    var now = new Date(), at = now.toLocaleString('id-ID', { dateStyle: 'long', timeStyle: 'short' });
    var by = (S.user && (S.user.nama || S.user.username)) || '';
    var satker = (S.meta && S.meta.satker) || '';
    loading(true);
    var p = withToken('apiLogReport', format, info);
    if (format === 'xlsx') {
      p.then(ensureXlsx).then(function () {
        var aoa = [['No'].concat(cols.map(function (c) { return c.label; }))].concat(list.map(function (r, i) { return [i + 1].concat(cols.map(function (c) { return cell(r, c); })); }));
        var ws = XLSX.utils.aoa_to_sheet(aoa);
        ws['!cols'] = [{ wch: 5 }].concat(cols.map(function (c) { return { wch: /Nama|Jabatan$|Unit|Keterangan|Sumber|oleh|Alamat/.test(c.label) ? 30 : Math.max(10, c.label.length + 2) }; }));
        ws['!autofilter'] = { ref: XLSX.utils.encode_range({ s: { r: 0, c: 0 }, e: { r: aoa.length - 1, c: cols.length } }) };
        var meta = XLSX.utils.aoa_to_sheet([['NOMINATIF PEGAWAI — RAHASIA'], [satker], [], ['Cakupan', scopeText], ['Jumlah pegawai', list.length], ['Kelompok kolom', groups.map(function (g) { return g.label; }).join(', ')],
          ['Data per', d8(now)], ['Dicetak oleh', by], ['Waktu cetak', at], [],
          ['Keterangan', 'Data impor digabung dengan hasil pemutakhiran layanan kepegawaian; hasil pemutakhiran diutamakan. Kolom "Sumber data" menunjukkan pegawai yang datanya sudah dimutakhirkan.'],
          ['Peringatan', 'Dokumen ini memuat data kepegawaian yang bersifat rahasia. Jangan disebarluaskan.']]);
        meta['!cols'] = [{ wch: 18 }, { wch: 90 }];
        var wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, ws, 'Nominatif'); XLSX.utils.book_append_sheet(wb, meta, 'Keterangan');
        XLSX.writeFile(wb, 'Nominatif_Pegawai_' + dateTag() + '.xlsx');
        toast('Nominatif Excel diunduh (' + list.length + ' pegawai).');
      }).catch(function (e) { toast(e.message); }).finally(function () { loading(false); });
      return;
    }
    p.then(function () {
      var area = clear($('printArea'));
      var gspan = []; cols.forEach(function (c) { var last = gspan[gspan.length - 1]; if (last && last.g === c.group) last.n++; else gspan.push({ g: c.group, n: 1 }); });
      var anyMark = false;
      var body = list.map(function (r, i) {
        return h('tr', {}, h('td', { class: 'num', text: String(i + 1) }), cols.map(function (c) {
          var v = String(cell(r, c)), m = marked(r, c); if (m) anyMark = true;
          return h('td', { class: (m ? 'upd' : '') + (/^\d{4}-\d{2}-\d{2}$/.test(v) ? ' nw' : ''), text: v + (m ? '*' : '') });
        }));
      });
      append(area, h('div', { class: 'rp rp-land rp-nom' },
        h('div', { class: 'rp-head' },
          h('div', {}, h('div', { class: 'rp-title', text: 'Nominatif Pegawai' }), h('div', { class: 'rp-sub', text: satker }), h('div', { class: 'rp-sub', text: 'Cakupan: ' + scopeText + ' · ' + list.length + ' pegawai · data per ' + d8(now) })),
          h('div', { class: 'rp-meta' }, h('div', { class: 'rp-conf', text: 'RAHASIA' }), h('div', { text: 'Dicetak oleh ' + by }), h('div', { text: at }))),
        h('table', {}, h('thead', {},
          h('tr', {}, h('th', { rowspan: 2, text: 'No' }), gspan.map(function (g) { return h('th', { colspan: g.n, class: 'grp', text: g.g }); })),
          h('tr', {}, cols.map(function (c) { return h('th', { text: c.label }); }))), h('tbody', {}, body)),
        h('p', { class: 'rp-note', text: (anyMark ? '* Nilai hasil pemutakhiran layanan kepegawaian (diutamakan atas data impor). ' : '') + 'Data impor digabung dengan hasil pemutakhiran.' }),
        h('div', { class: 'rp-foot', text: 'RAHASIA — Dokumen ini memuat data kepegawaian. Jangan disebarluaskan. Dicetak dari Dashboard Kepegawaian oleh ' + by + ', ' + at + '.' })));
      document.body.classList.add('printing');
      var done = function () { document.body.classList.remove('printing'); clear($('printArea')); window.removeEventListener('afterprint', done); };
      window.addEventListener('afterprint', done);
      setTimeout(function () { window.print(); }, 150);
    }).catch(function (e) { toast(e.message); }).finally(function () { loading(false); });
  }
  function d8(dt) { var B = ['Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni', 'Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember']; return dt.getDate() + ' ' + B[dt.getMonth()] + ' ' + dt.getFullYear(); }

  /* ===================== DAFTAR NOMINATIF (basis data utama) ===================== */
  /** Setelah data pegawai berubah di tab mana pun: muat ulang tab yang aktif; tab lain memuat ulang saat dibuka. */
  function activeTab() { var b = document.querySelector('#tabs button.active'), t = b ? b.getAttribute('data-tab') : ''; return t === 'layanan' ? (S.laySub || 'layanan') : t; }
  function laySaved(reopenId) {
    S.dashDirty = true;
    var t = activeTab();
    if (t === 'nominatif') loadNominatif(reopenId);
    else if (t === 'tubel') loadTubel();
    else loadLayanan();
  }
  var NOM_GOLS = ['I/a', 'I/b', 'I/c', 'I/d', 'II/a', 'II/b', 'II/c', 'II/d', 'III/a', 'III/b', 'III/c', 'III/d', 'IV/a', 'IV/b', 'IV/c', 'IV/d', 'IV/e'];
  S.nomCols = { kedudukan: 1, jabatan: 1, kp: 1, kgb: 1 };
  var NOM_TINDAK = [['', 'Semua (tanpa filter tambahan)'],
    ['Tindak lanjut', [['any', 'Semua yang perlu tindak lanjut'], ['konflik', '⚠ Data impor berubah (perlu ditinjau)'], ['kgb', 'KGB jatuh tempo ≤ 3 bulan'], ['kp', 'Memenuhi syarat KP'],
      ['slks', 'Memenuhi syarat Satyalancana'], ['pensiun', 'Pensiun ≤ 12 bulan'], ['tubel', 'Tugas belajar berakhir ≤ 3 bulan / lewat'], ['usul', 'Punya usulan aktif']]],
    ['Kelengkapan data', [['kurang', 'Belum lengkap (salah satu bagian)'], ['L:pendidikan', 'Pendidikan belum diisi'], ['L:tmt_gol', 'TMT golongan belum diisi'], ['L:tmt_kgb', 'TMT KGB belum diisi'],
      ['L:slks', 'Satyalancana belum dicatat'], ['L:jabatan', 'Data jabatan belum lengkap'], ['L:pribadi', 'Data pribadi belum lengkap'], ['E:alamat', 'Alamat belum diisi'], ['E:no_hp', 'Nomor HP belum diisi'],
      ['E:status_kawin', 'Status pernikahan belum diisi'], ['E:jml_anak', 'Jumlah anak belum diisi']]],
    ['Jabatan & kelas', [['J:notmt', 'TMT jabatan belum diisi'], ['J:nokelas', 'Kelas jabatan belum diisi'], ['J:beda', 'Kelas berbeda dengan peta jabatan'], ['J:luar', 'Jabatan tidak ada di peta jabatan'], ['J:upd', 'Jabatan sudah dimutakhirkan']]],
    ['Pemutakhiran', [['upd', 'Sudah dimutakhirkan'], ['noupd', 'Belum pernah dimutakhirkan']]]];
  function nomUsulan(r) { return ((S.lay && S.lay.usulan) || []).filter(function (u) { return u.nip === r.nip && u.nama === r.nama; }); }
  function nomTindak(r) {
    var t = [];
    if (r.purna) return [['Purna tugas', 'muted']];
    if (r.konflik && r.konflik.length) t.push(['⚠ Data impor berubah', 'kurang', 'konflik']);
    if (r.kgbDays != null && r.kgbDays <= 92) t.push([r.kgbDays < 0 ? 'KGB terlewat' : 'KGB ' + r.kgbDays + ' hr', 'lebih', 'kgb']);
    if (r.kpEligible) t.push(['KP → ' + r.kpNaikKe, 'lebih', 'kp']);
    if (r.slksEligible && r.slksEligible.length) t.push(['SLKS ' + roman(r.slksEligible[r.slksEligible.length - 1]), 'lebih', 'slks']);
    if (r.pensiunDays != null && r.pensiunDays <= 366) t.push(['Pensiun ' + (r.pensiunDays < 0 ? 'lewat' : Math.max(0, Math.round(r.pensiunDays / 30.5)) + ' bln'), 'lebih', 'pensiun']);
    if (r.kedBase === 'Tugas Belajar' && r.tubelDays != null && r.tubelDays <= 92) t.push(['Tubel ' + (r.tubelDays < 0 ? 'lewat' : 'berakhir ' + r.tubelDays + ' hr'), 'lebih', 'tubel']);
    if (nomUsulan(r).some(function (u) { return u.status === 'Diajukan' || u.status === 'Diproses'; })) t.push(['Usulan aktif', 'pas', 'usul']);
    if (!isLengkap(r)) t.push(['Belum lengkap', 'muted', 'kurang']);
    return t;
  }
  function loadNominatif(reopenId) {
    loading(true);
    withToken('apiGetLayanan').then(function (d) {
      S.lay = splitPurna(d); nomFilterOptions();
      if (S.nomPreset) { ['nomStatus', 'nomKed', 'nomJenis', 'nomGol', 'nomTindak'].forEach(function (x) { $(x).value = S.nomPreset[x] || ''; }); $('nomCari').value = S.nomPreset.cari || ''; S.nomPreset = null; }
      renderNominatif();
      if (reopenId) { var r = nomFind(reopenId); if (r) nomCard(r); }
    }).catch(function (e) { toast(e.message); }).finally(function () { loading(false); });
  }
  function nomFind(id) { var all = S.lay.rows.concat(S.lay.purnaRows || []); return all.filter(function (x) { return x.id === id; })[0] || null; }
  function nomFilterOptions() {
    var rows = S.lay.rows, fill = function (id, opts) {
      var el = $(id), v = el.value; clear(el);
      opts.forEach(function (o) { el.appendChild(h('option', { value: o[0], text: o[1] })); });
      if (opts.some(function (o) { return o[0] === v; })) el.value = v;
    };
    var uniq = function (k) { var m = {}; rows.forEach(function (r) { if (r[k]) m[r[k]] = (m[r[k]] || 0) + 1; }); return m; };
    var st = uniq('status'), jj = uniq('jenis_jabatan'), gg = uniq('golongan');
    fill('nomStatus', [['', 'Semua status']].concat(['PNS', 'CPNS', 'PPPK'].filter(function (x) { return st[x]; }).map(function (x) { return [x, x + ' (' + st[x] + ')']; })));
    fill('nomKed', [['', 'Semua kedudukan (aktif)'], ['Aktif', 'Aktif'], ['BKO di Tempat Lain', 'BKO di tempat lain'], ['Tugas Belajar', 'Tugas belajar'], ['lain', 'Kedudukan lain (dari data impor)'], ['purna', 'Purna tugas (' + (S.lay.purnaRows || []).length + ')']]);
    fill('nomJenis', [['', 'Semua jenis jabatan']].concat(Object.keys(jj).sort().map(function (x) { return [x, x + ' (' + jj[x] + ')']; })));
    fill('nomGol', [['', 'Semua golongan']].concat(Object.keys(gg).sort(function (a, b) { return NOM_GOLS.indexOf(b) - NOM_GOLS.indexOf(a) || a.localeCompare(b); }).map(function (x) { return [x, x + ' (' + gg[x] + ')']; })));
    (function () {
      var el = $('nomTindak'), v = el.value; clear(el);
      NOM_TINDAK.forEach(function (o) {
        if (typeof o[1] === 'string') el.appendChild(h('option', { value: o[0], text: o[1] }));
        else el.appendChild(h('optgroup', { label: o[0] }, o[1].map(function (x) { return h('option', { value: x[0], text: x[1] }); })));
      });
      el.value = v;
    })();
    var cb = clear($('nomCols'));
    nomKolom().concat([{ id: 'lengkap', label: 'Kelengkapan data' }]).forEach(function (g) {
      if (g.fixed) return;
      var on = !!S.nomCols[g.id];
      cb.appendChild(h('button', { type: 'button', class: 'chip-btn ' + (on ? 'y' : ''), 'data-g': g.id, text: (on ? '✓ ' : '') + g.label, onclick: function () { if (S.nomCols[g.id]) delete S.nomCols[g.id]; else S.nomCols[g.id] = 1; nomFilterOptions(); renderNominatif(); } }));
    });
  }
  function nomList() {
    var q = $('nomCari').value.trim().toLowerCase(), st = $('nomStatus').value, ked = $('nomKed').value, jj = $('nomJenis').value, gg = $('nomGol').value, td = $('nomTindak').value;
    var base = ked === 'purna' ? (S.lay.purnaRows || []) : S.lay.rows;
    return base.filter(function (r) {
      if (q && (r.nama + ' ' + r.nip + ' ' + r.jabatan).toLowerCase().indexOf(q) < 0) return false;
      if (st && r.status !== st) return false;
      if (ked === 'lain') { if (['Aktif', 'BKO di Tempat Lain', 'Tugas Belajar', ''].indexOf(r.kedBase || '') >= 0) return false; }
      else if (ked && ked !== 'purna') { if (ked === 'Aktif' ? !(r.kedBase === 'Aktif' || !r.kedBase) : r.kedBase !== ked) return false; }
      if (jj && r.jenis_jabatan !== jj) return false;
      if (gg && r.golongan !== gg) return false;
      if (td === 'upd') return r.upd.length > 0;
      if (td === 'noupd') return !r.upd.length;
      if (td.indexOf('L:') === 0) return !r.lengkap[td.slice(2)];
      if (td.indexOf('E:') === 0) return String(r[td.slice(2)] || '') === '';
      if (td === 'J:notmt') return !r.tmt_jabatan;
      if (td === 'J:nokelas') return !r.kelas_jabatan;
      if (td === 'J:beda') return !!(r.kelasPeta && r.kelas_jabatan && r.kelasPeta !== r.kelas_jabatan);
      if (td === 'J:luar') return !r.kelasPeta;
      if (td === 'J:upd') return !!r.jabUpdated;
      if (td === 'any') return nomTindak(r).some(function (t) { return t[2] && t[2] !== 'kurang'; });
      if (td) return nomTindak(r).some(function (t) { return t[2] === td; });
      return true;
    });
  }
  function nomCell(r, c) { var v = typeof c[1] === 'function' ? c[1](r) : r[c[1]]; return v == null ? '' : String(v); }
  function renderNominatif() {
    var all = S.lay.rows, list = nomList();
    var cnt = function (fn) { return all.filter(fn).length; };
    var kp = clear($('nomKpis'));
    var tile = function (l, v, set) { return h('div', { class: 'kpi clickable', title: 'Saring daftar', onclick: set }, h('div', { class: 'k-label', text: l }), h('div', { class: 'k-val', text: fmt(v) })); };
    var setF = function (id, v) { return function () { ['nomStatus', 'nomKed', 'nomJenis', 'nomGol', 'nomTindak'].forEach(function (x) { $(x).value = ''; }); $(id).value = v; renderNominatif(); }; };
    append(kp, [tile('Pegawai ASN aktif', all.length, setF('nomTindak', '')),
      tile('PNS', cnt(function (r) { return r.status === 'PNS'; }), setF('nomStatus', 'PNS')), tile('PPPK', cnt(function (r) { return r.status === 'PPPK'; }), setF('nomStatus', 'PPPK')),
      tile('Tugas belajar', cnt(function (r) { return r.kedBase === 'Tugas Belajar'; }), setF('nomKed', 'Tugas Belajar')),
      tile('Perlu tindak lanjut', cnt(function (r) { return nomTindak(r).some(function (t) { return t[2] && t[2] !== 'kurang'; }); }), setF('nomTindak', 'any')),
      tile('Data belum lengkap', cnt(function (r) { return !isLengkap(r); }), setF('nomTindak', 'kurang')),
      tile('Sudah dimutakhirkan', cnt(function (r) { return r.upd.length; }), setF('nomTindak', 'upd'))]);
    var nk = all.filter(function (r) { return r.konflik && r.konflik.length; }).length, al = clear($('nomAlert'));
    show(al, nk > 0 && $('nomTindak').value !== 'konflik');
    if (nk) append(al, [h('span', { text: '⚠ ' + nk + ' pegawai: data impor terbaru berbeda dengan hasil pemutakhiran. ' }),
      h('button', { type: 'button', class: 'btn warn sm', text: 'Tampilkan', onclick: function () { ['nomStatus', 'nomKed', 'nomJenis', 'nomGol'].forEach(function (x) { $(x).value = ''; }); $('nomTindak').value = 'konflik'; renderNominatif(); } })]);
    var groups = nomKolom().filter(function (g) { return !g.fixed && S.nomCols[g.id]; });
    var cols = []; groups.forEach(function (g) { g.cols.forEach(function (c) { cols.push(c); }); });
    $('nomNote').textContent = fmt(list.length) + ' pegawai ditampilkan' + (list.length !== all.length && $('nomKed').value !== 'purna' ? ' dari ' + fmt(all.length) : '') + ' · data per ' + (S.lay.asOf || '');
    var t = clear($('tblNom'));
    var hr1 = h('tr', {}, h('th', { rowspan: 2, text: 'No' }), h('th', { rowspan: 2, class: 'nom-first', text: 'Nama / NIP' }), h('th', { rowspan: 2, text: 'Status' }),
      groups.map(function (g) { return h('th', { colspan: g.cols.length, class: 'grp', text: g.label }); }), S.nomCols.lengkap ? h('th', { rowspan: 2, text: 'Kelengkapan (klik untuk memutakhirkan)' }) : null, h('th', { rowspan: 2, text: 'Tindak lanjut' }));
    var hr2 = h('tr', {}, cols.map(function (c) { return h('th', { text: c[0] }); }));
    t.appendChild(h('thead', {}, groups.length ? [hr1, hr2] : hr1));
    var tb = h('tbody');
    if (!list.length) tb.appendChild(h('tr', {}, h('td', { colspan: cols.length + 5, class: 'muted', text: 'Tidak ada pegawai sesuai filter.' })));
    list.forEach(function (r, i) {
      tb.appendChild(h('tr', { class: 'nom-row', onclick: function () { nomCard(r); } }, h('td', { class: 'num', text: String(i + 1) }),
        h('td', { class: 'nom-first' }, h('a', { href: '#', class: 'nom-name', text: r.nama, onclick: function (e) { e.preventDefault(); } }), h('div', { class: 'unit-split', text: r.nip })),
        h('td', { text: r.status }),
        cols.map(function (c) { var v = nomCell(r, c), up = c[2] && r.upd.indexOf(c[2]) >= 0 && v !== ''; return h('td', { class: /Alamat|Jabatan$|Keterangan/.test(c[0]) ? 'wraptxt' : '' }, v || h('span', { class: 'muted', text: '—' }), up ? h('span', { class: 'upd-dot', title: 'Hasil pemutakhiran' }) : null); }),
        S.nomCols.lengkap ? h('td', {}, h('div', { class: 'chk' }, [['Jabatan', 'jabatan', 'jabatan'], ['Pendidikan', 'pendidikan', 'pendidikan'], ['Golongan', 'tmt_gol', 'kp'], ['KGB', 'tmt_kgb', 'kgb'], ['Satyalancana', 'slks', 'slks'], ['Data pribadi', 'pribadi', 'pribadi']].map(function (c) {
          var ok = r.lengkap[c[1]];
          return h('button', { type: 'button', class: 'chip-btn ' + (ok ? 'y' : 'n'), text: (ok ? '✓ ' : '✗ ') + c[0], title: 'Mutakhirkan ' + SEC_LABEL[c[2]].toLowerCase(), onclick: function (e) { e.stopPropagation(); profilForm(r, c[2]); } });
        }))) : null,
        h('td', {}, nomTindak(r).map(function (x) { return h('span', { class: 'st sm ' + x[1], text: x[0] }); }))));
    });
    t.appendChild(tb);
  }
  ['nomCari'].forEach(function (id) { $(id).addEventListener('input', renderNominatif); });
  ['nomStatus', 'nomKed', 'nomJenis', 'nomGol', 'nomTindak'].forEach(function (id) { $(id).addEventListener('change', renderNominatif); });
  $('btnNomReset').addEventListener('click', function () { $('nomCari').value = ''; ['nomStatus', 'nomKed', 'nomJenis', 'nomGol', 'nomTindak'].forEach(function (x) { $(x).value = ''; }); renderNominatif(); });

  /** Kartu pegawai: semua bagian data + pemutakhiran + usulan, satu tempat. */
  function nomCard(r) {
    var dash = function (v) { return v === '' || v == null ? '—' : String(v); };
    var kv = function (pairs) { return h('dl', { class: 'kv' }, pairs.map(function (p) { var up = p[2] && r.upd.indexOf(p[2]) >= 0 && p[1]; return [h('dt', { text: p[0] }), h('dd', {}, dash(p[1]), up ? h('span', { class: 'upd-dot', title: 'Hasil pemutakhiran' }) : null)]; })); };
    var b = function (label, fn, cls) { return h('button', { type: 'button', class: 'btn sm ' + (cls || 'ghost'), text: label, onclick: fn }); };
    var sec = function (title, body, actions, warn) { return h('div', { class: 'nom-sec' + (warn ? ' warn' : '') }, h('div', { class: 'nom-sec-h' }, h('b', { text: title }), h('div', { class: 'row' }, actions)), body); };
    var mut = function (k) { return b('Mutakhirkan', function () { profilForm(r, k); }); };
    var pns = r.status === 'PNS';
    var tubel = r.kedBase === 'Tugas Belajar';
    var kedTxt = r.purna ? 'Purna tugas' + (r.tmt_purna ? ' (TMT ' + r.tmt_purna + ')' : '') : r.kedBase || r.kedudukan || 'Aktif';
    var kedPairs = [['Kedudukan', kedTxt, 'kedudukan']];
    if (r.kedBase === 'BKO di Tempat Lain') kedPairs.push(['BKO di', r.bko_tempat], ['No. SK BKO', r.no_sk_bko]);
    if (tubel) kedPairs.push(['Kategori', r.tubel_kategori || 'belum diisi'], ['Pendidikan', [r.tubel_jenjang, r.tubel_prodi].filter(Boolean).join(' ')], ['Perguruan tinggi', [r.tubel_pt, r.tubel_negara].filter(Boolean).join(' · ')],
      ['Jangka waktu', r.tubel_mulai ? r.tubel_mulai + ' s.d. ' + (r.tubel_selesai || '?') + (r.tubelDays != null ? (r.tubelDays < 0 ? ' (lewat ' + (-r.tubelDays) + ' hari)' : ' (' + r.tubelDays + ' hari lagi)') : '') : ''], ['No. SK tubel', r.no_sk_tubel]);
    var us = nomUsulan(r);
    var tindak = nomTindak(r);
    var body = [
      h('div', { class: 'nom-card-h' }, h('div', {}, h('h3', { style: 'margin:0', text: r.nama }), h('div', { class: 'hint', text: [r.nip, r.status, r.golongan, r.jabatan, r.unit].filter(Boolean).join(' · ') })),
        h('div', { class: 'row' }, tindak.map(function (x) { return h('span', { class: 'st sm ' + x[1], text: x[0] }); }))),
      r.konflik && r.konflik.length ? h('div', { class: 'msg warn' }, 'Data impor terbaru berbeda dengan hasil pemutakhiran pada ' + r.konflik.length + ' kolom. ', b('Tinjau', function () { reviewForm(r); }, 'warn')) : null,
      h('div', { class: 'nom-grid' },
        sec('Status kedudukan', kedPairs.length ? kv(kedPairs) : null, [tubel || r.purna ? null : b('Jadikan tugas belajar', function () { tubelForm(r); }), tubel ? b('Rincian tugas belajar', function () { tubelForm(r); }, 'primary') : null, tubel ? b('Aktif kembali', function () { tubelSelesai(r); }) : null, mut('kedudukan')], tubel && (!r.tubel_kategori || (r.tubelDays != null && r.tubelDays <= 92))),
        sec('Jabatan', kv([['Jenis', r.jenis_jabatan], ['Jabatan', r.jabatan, 'jabatan'], ['Kelas', r.kelas_jabatan + (r.kelasPeta && r.kelasPeta !== r.kelas_jabatan ? ' (peta: ' + r.kelasPeta + ')' : ''), 'kelas_jabatan'], ['TMT jabatan', r.tmt_jabatan, 'tmt_jabatan'], ['No. SK', r.no_sk_jabatan, 'no_sk_jabatan']]), [mut('jabatan')]),
        sec('Pangkat / golongan (KP)', kv([['Golongan', r.golongan, 'golongan'], ['TMT golongan', r.tmt_gol, 'tmt_gol'], ['No. SK KP', r.no_sk_kp, 'no_sk_kp'], ['KP berikutnya', r.kpEligible ? r.kpNaikKe + ' (periode ' + r.kpPeriode + ')' : (pns ? 'belum memenuhi masa 4 tahun' : '')]]),
          [r.kpEligible ? b('Usulkan KP', function () { usulkan(r, 'KP', r.golongan + ' → ' + r.kpNaikKe, r.kpPeriode); }, 'primary') : null, mut('kp')], r.kpEligible),
        sec('Kenaikan gaji berkala (KGB)', kv([['TMT KGB terakhir', r.tmt_kgb, 'tmt_kgb'], ['No. SK KGB', r.no_sk_kgb, 'no_sk_kgb'], ['KGB berikutnya', r.kgbNext ? r.kgbNext + (r.kgbEst ? ' (perkiraan)' : '') + (r.kgbDays != null ? (r.kgbDays < 0 ? ' · terlewat' : ' · ' + r.kgbDays + ' hari lagi') : '') : '']]),
          [r.kgbNext && r.kgbDays != null && r.kgbDays <= 92 ? b('Usulkan KGB', function () { usulkan(r, 'KGB', 'KGB ' + r.golongan, r.kgbNext); }, 'primary') : null, mut('kgb')], r.kgbDays != null && r.kgbDays <= 92),
        sec('Pendidikan terakhir', kv([['Jenjang', r.pendidikan, 'pendidikan'], ['Jurusan', r.jurusan, 'jurusan'], ['Tahun lulus', r.tahun_lulus, 'tahun_lulus']]), [mut('pendidikan')]),
        pns ? sec('Satyalancana Karya Satya', kv([['X tahun', r.slks10, 'slks10'], ['XX tahun', r.slks20, 'slks20'], ['XXX tahun', r.slks30, 'slks30'], ['Memenuhi syarat', (r.slksEligible || []).map(function (n) { return roman(n) + ' tahun'; }).join(', ') || (r.slksUpcoming ? roman(r.slksUpcoming.level) + ' tahun pada ' + r.slksUpcoming.tanggal : '')]]),
          [r.slksEligible && r.slksEligible.length ? b('Usulkan', function () { var lv = r.slksEligible[r.slksEligible.length - 1]; usulkan(r, 'Satyalancana', 'Satyalancana Karya Satya ' + roman(lv) + ' tahun', String(new Date().getFullYear())); }, 'primary') : null, mut('slks')], r.slksEligible && r.slksEligible.length) : null,
        sec('Masa kerja & pensiun', kv([['TMT CPNS', r.tmt_cpns], ['Masa kerja', r.masaKerja], ['Usia', r.usia], ['BUP', r.bup], ['TMT pensiun', r.tmtPensiun]]),
          [pns && r.tmtPensiun && !r.purna && r.pensiunDays != null && r.pensiunDays <= 731 ? b('Usulkan pensiun', function () { usulkan(r, 'Pensiun', 'Pensiun BUP ' + r.bup + ' tahun', r.tmtPensiun); }, r.pensiunDays != null && r.pensiunDays <= 366 ? 'primary' : 'ghost') : null,
           pns && !r.purna ? b('Tetapkan purna tugas', function () { profilForm(r, 'kedudukan'); }) : null], r.pensiunDays != null && r.pensiunDays <= 366),
        sec('Data pribadi', kv([['Tanggal lahir', r.tgl_lahir, 'tgl_lahir'], ['Alamat', r.alamat, 'alamat'], ['Nomor HP', r.no_hp, 'no_hp'], ['Status pernikahan', r.status_kawin, 'status_kawin'], ['Jumlah anak', r.jml_anak, 'jml_anak']]), [mut('pribadi')])),
      h('div', { class: 'nom-sec' }, h('div', { class: 'nom-sec-h' }, h('b', { text: 'Usulan layanan (' + us.length + ')' })),
        us.length ? h('table', { class: 'tbl' }, h('thead', {}, h('tr', {}, ['ID', 'Jenis', 'Detail', 'Target', 'Status', 'Catatan'].map(function (c) { return h('th', { text: c }); }))),
          h('tbody', {}, us.map(function (u) { return h('tr', {}, h('td', { text: u.id }), h('td', { text: u.jenis }), h('td', { text: u.detail }), h('td', { text: u.target }), h('td', {}, h('span', { class: 'st ' + (u.status === 'Selesai' ? 'pas' : u.status === 'Ditolak' ? 'kurang' : 'lebih'), text: u.status })), h('td', { text: u.catatan })); })))
          : h('div', { class: 'hint', text: 'Belum ada usulan. Status usulan diubah di Layanan Kepegawaian › Usulan & Status.' })),
      h('div', { class: 'hint', text: r.diubah ? 'Terakhir dimutakhirkan: ' + r.diubah : 'Belum pernah dimutakhirkan — seluruh nilai berasal dari data impor.' }),
      h('div', { class: 'row end' }, b('Mutakhirkan semua bagian', function () { profilForm(r, ['kedudukan', 'jabatan', 'pendidikan', 'kp', 'kgb'].concat(pns ? ['slks'] : []).concat(['pribadi'])); }), h('button', { class: 'btn primary', text: 'Tutup', onclick: closeModal }))
    ];
    openModal(body);
    $('modalCard').classList.add('wide', 'xwide');
  }
  $('btnNomEkspor').addEventListener('click', function () {
    if (!S.lay) return toast('Data belum dimuat.');
    var list = nomList(), groups = nomKolom().filter(function (g) { return g.fixed || S.nomCols[g.id]; });
    var radio = function (name, val, text, checked) { return h('label', { class: 'opt' }, h('input', { type: 'radio', name: name, value: val, checked: checked || null }), ' ' + text); };
    var val = function (name) { var x = document.querySelector('#modalCard input[name="' + name + '"]:checked'); return x ? x.value : ''; };
    openModal([h('h3', { text: 'Ekspor daftar nominatif' }), h('p', { class: 'hint', text: 'Kolom mengikuti pilihan kolom yang tampil: ' + groups.map(function (g) { return g.label; }).join(', ') + '.' }),
      h('h4', { text: 'Cakupan' }), h('div', { class: 'opt-col' }, radio('nxScope', 'f', 'Sesuai filter saat ini (' + fmt(list.length) + ' pegawai)', true), radio('nxScope', 'all', 'Semua pegawai ASN aktif (' + fmt(S.lay.rows.length) + ')')),
      h('h4', { text: 'Urutan' }), h('div', { class: 'opt-col row' }, radio('nxSort', 'tampil', 'Seperti tampilan', true), radio('nxSort', 'nama', 'Nama'), radio('nxSort', 'gol', 'Golongan tertinggi'), radio('nxSort', 'kelas', 'Kelas jabatan tertinggi')),
      h('h4', { text: 'Format' }), h('div', { class: 'opt-col row' }, radio('nxFmt', 'xlsx', 'Excel (.xlsx)', true), radio('nxFmt', 'pdf', 'PDF (A4 mendatar)')),
      h('div', { class: 'row end' }, h('button', { class: 'btn ghost', text: 'Batal', onclick: closeModal }), h('button', { class: 'btn primary', text: 'Ekspor', onclick: function () {
        var all = val('nxScope') === 'all', fm = val('nxFmt') || 'xlsx', so = val('nxSort'), l = all ? S.lay.rows.slice() : list.slice();
        if (so !== 'tampil') l.sort(function (a, b) {
          if (so === 'gol') return NOM_GOLS.indexOf(b.golongan) - NOM_GOLS.indexOf(a.golongan) || a.nama.localeCompare(b.nama);
          if (so === 'kelas') return (Number(b.kelas_jabatan) || 0) - (Number(a.kelas_jabatan) || 0) || a.nama.localeCompare(b.nama);
          return a.nama.localeCompare(b.nama);
        });
        if (!l.length) return toast('Tidak ada pegawai pada cakupan ini.');
        closeModal(); exportNominatif(l, groups, fm, all ? 'Semua pegawai ASN' : 'Daftar Nominatif (sesuai filter)');
      } }))]);
  });

  /* ---------- Cetak nominatif per kelompok: status (PNS/PPPK/alih daya) dan jenis jabatan (struktural/fungsional/pelaksana) ---------- */
  var NC_STATUS = [['PNS', 'PNS'], ['PPPK', 'PPPK'], ['AD', 'Alih daya']], NC_JENIS = [['Struktural', 'Struktural'], ['Fungsional', 'Fungsional'], ['Pelaksana', 'Pelaksana']];
  function ncStatus(r) { return r._ad ? 'AD' : r.status === 'PPPK' ? 'PPPK' : 'PNS'; }
  function ncJenis(r) { if (r._ad) return ''; var j = r.jenis_jabatan || ''; return /JPT|Administrator|Pengawas|Struktural/.test(j) ? 'Struktural' : j === 'Fungsional' ? 'Fungsional' : 'Pelaksana'; }
  function ncStrukRank(r) { var j = r.jenis_jabatan || ''; return j === 'JPT' ? 0 : j === 'Administrator' ? 1 : j === 'Pengawas' ? 2 : 3; }
  function ncPegawai() {
    var asn = S.lay.rows.slice(), ad = (S.lay.nonAsn || []).map(function (x) { return Object.assign({ _ad: true, status: 'Alih daya', nip: '', golongan: '', kelas_jabatan: '' }, x); });
    return asn.concat(ad);
  }
  $('btnNomCetak').addEventListener('click', function () {
    if (!S.lay) return toast('Data belum dimuat.');
    var all = ncPegawai();
    var radio = function (name, val, text, checked) { return h('label', { class: 'opt' }, h('input', { type: 'radio', name: name, value: val, checked: checked || null }), ' ' + text); };
    var cbx = function (name, val, text) { return h('label', { class: 'opt' }, h('input', { type: 'checkbox', name: name, value: val, checked: true }), ' ' + text); };
    var val = function (name) { var x = document.querySelector('#modalCard input[name="' + name + '"]:checked'); return x ? x.value : ''; };
    var vals = function (name) { return [].map.call(document.querySelectorAll('#modalCard input[name="' + name + '"]:checked'), function (x) { return x.value; }); };
    var cnt = function (f) { return all.filter(f).length; };
    var info = h('p', { class: 'hint' }), err = h('div', { class: 'msg err hidden' });
    var upd = function () { var L = ncSelect(all, vals('ncSt'), vals('ncJn')); info.textContent = L.length + ' pegawai akan dicetak dalam ' + ncGroups(L, val('ncBy')).length + ' kelompok.'; };
    openModal([h('h3', { text: 'Cetak nominatif pegawai per kelompok' }),
      h('p', { class: 'hint', text: 'Mencakup seluruh pegawai aktif (tidak termasuk purna tugas), tidak terpengaruh filter di tabel. Data mengikuti hasil pemutakhiran terakhir.' }),
      h('h4', { text: 'Kelompokkan berdasarkan' }),
      h('div', { class: 'opt-col' }, radio('ncBy', 'status', 'Status kepegawaian — PNS, PPPK, alih daya', true), radio('ncBy', 'jenis', 'Jenis jabatan — struktural, fungsional, pelaksana (alih daya terpisah)'), radio('ncBy', 'both', 'Status × jenis jabatan — mis. PNS struktural, PNS fungsional, PPPK pelaksana, …')),
      h('h4', { text: 'Status yang dicetak' }),
      h('div', { class: 'opt-col row' }, NC_STATUS.map(function (x) { return cbx('ncSt', x[0], x[1] + ' (' + cnt(function (r) { return ncStatus(r) === x[0]; }) + ')'); })),
      h('h4', { text: 'Jenis jabatan yang dicetak (ASN)' }),
      h('div', { class: 'opt-col row' }, NC_JENIS.map(function (x) { return cbx('ncJn', x[0], x[1] + ' (' + cnt(function (r) { return ncJenis(r) === x[0]; }) + ')'); })),
      h('h4', { text: 'Urutan dalam kelompok' }),
      h('div', { class: 'opt-col row' }, radio('ncSort', 'kelas', 'Kelas jabatan tertinggi', true), radio('ncSort', 'gol', 'Golongan tertinggi'), radio('ncSort', 'nama', 'Nama (A–Z)')),
      h('h4', { text: 'Format' }),
      h('div', { class: 'opt-col row' }, radio('ncFmt', 'pdf', 'PDF (A4 mendatar)', true), radio('ncFmt', 'xlsx', 'Excel (rekap + satu lembar per kelompok)')),
      info, err,
      h('div', { class: 'row end' }, h('button', { class: 'btn ghost', text: 'Batal', onclick: closeModal }), h('button', { class: 'btn primary', text: 'Cetak', onclick: function () {
        var L = ncSelect(all, vals('ncSt'), vals('ncJn')); if (!L.length) return msg(err, 'Tidak ada pegawai pada pilihan ini.', 'err');
        var by = val('ncBy') || 'status', G = ncGroups(L, by), so = val('ncSort'), fm = val('ncFmt') || 'pdf';
        G.forEach(function (g) { g.rows.sort(ncSorter(so)); });
        closeModal(); ncCetak(G, L.length, by, fm);
      } }))]);
    $('modalCard').classList.add('wide');
    document.querySelectorAll('#modalCard input').forEach(function (x) { x.addEventListener('change', upd); }); upd();
  });
  function ncSelect(all, st, jn) { return all.filter(function (r) { return st.indexOf(ncStatus(r)) >= 0 && (r._ad || jn.indexOf(ncJenis(r)) >= 0); }); }
  function ncGroups(L, by) {
    var defs = [];
    if (by === 'status') defs = NC_STATUS.map(function (s) { return { key: s[0], label: s[1], f: function (r) { return ncStatus(r) === s[0]; } }; });
    else if (by === 'jenis') defs = NC_JENIS.map(function (j) { return { key: j[0], label: 'Jabatan ' + j[1], f: function (r) { return !r._ad && ncJenis(r) === j[0]; } }; }).concat([{ key: 'AD', label: 'Alih daya', f: function (r) { return r._ad; } }]);
    else NC_STATUS.forEach(function (s) {
      if (s[0] === 'AD') defs.push({ key: 'AD', label: 'Alih daya', f: function (r) { return r._ad; } });
      else NC_JENIS.forEach(function (j) { defs.push({ key: s[0] + '-' + j[0], label: s[1] + ' — jabatan ' + j[1].toLowerCase(), f: function (r) { return ncStatus(r) === s[0] && ncJenis(r) === j[0]; } }); });
    });
    return defs.map(function (d) { return { key: d.key, label: d.label, rows: L.filter(d.f) }; }).filter(function (g) { return g.rows.length; });
  }
  function ncSorter(so) {
    return function (a, b) {
      if (so === 'nama') return a.nama.localeCompare(b.nama);
      var s0 = ncStrukRank(a) - ncStrukRank(b); if (s0) return s0;
      if (so === 'gol') return NOM_GOLS.indexOf(b.golongan) - NOM_GOLS.indexOf(a.golongan) || (Number(b.kelas_jabatan) || 0) - (Number(a.kelas_jabatan) || 0) || a.nama.localeCompare(b.nama);
      return (Number(b.kelas_jabatan) || 0) - (Number(a.kelas_jabatan) || 0) || NOM_GOLS.indexOf(b.golongan) - NOM_GOLS.indexOf(a.golongan) || a.nama.localeCompare(b.nama);
    };
  }
  var NC_COLS_ASN = [['Nama', function (r) { return r.nama; }], ['NIP / NI PPPK', function (r) { return r.nip; }], ['L/P', function (r) { return r.jk; }], ['Gol.', function (r) { return r.golongan; }],
    ['Jabatan', function (r) { return r.jabatan; }], ['Kelas', function (r) { return r.kelas_jabatan; }], ['Pendidikan', function (r) { return [r.pendidikan, r.jurusan].filter(Boolean).join(' – '); }],
    ['TMT jabatan', function (r) { return r.tmt_jabatan || ''; }], ['Kedudukan', function (r) { return r.kedBase && r.kedBase !== 'Aktif' ? r.kedBase : 'Aktif'; }]];
  var NC_COLS_AD = [['Nama', function (r) { return r.nama; }], ['L/P', function (r) { return r.jk; }], ['Jabatan / posisi', function (r) { return r.jabatan; }],
    ['Pendidikan', function (r) { return [r.pendidikan, r.jurusan].filter(Boolean).join(' – '); }], ['Unit', function (r) { return r.unit || ''; }]];
  function ncCols(g) { return g.key === 'AD' ? NC_COLS_AD : NC_COLS_ASN; }
  function ncRekap(G, tot) {
    return [['Kelompok', 'Laki-laki', 'Perempuan', 'Jumlah', 'Persentase']].concat(G.map(function (g) {
      var l = g.rows.filter(function (r) { return /^l/i.test(r.jk); }).length, p = g.rows.filter(function (r) { return /^p/i.test(r.jk); }).length;
      return [g.label, l, p, g.rows.length, pctTxt(pct(g.rows.length, tot))];
    })).concat([['Jumlah', G.reduce(function (a, g) { return a + g.rows.filter(function (r) { return /^l/i.test(r.jk); }).length; }, 0), G.reduce(function (a, g) { return a + g.rows.filter(function (r) { return /^p/i.test(r.jk); }).length; }, 0), tot, '100%']]);
  }
  function ncCetak(G, tot, by, fm) {
    var byTxt = by === 'status' ? 'status kepegawaian' : by === 'jenis' ? 'jenis jabatan' : 'status kepegawaian dan jenis jabatan';
    var judul = 'Daftar Nominatif Pegawai per ' + byTxt.charAt(0).toUpperCase() + byTxt.slice(1);
    var by_ = (S.user && (S.user.nama || S.user.username)) || '', at = new Date().toLocaleString('id-ID', { dateStyle: 'long', timeStyle: 'short' });
    loading(true);
    withToken('apiLogReport', fm, { names: true, filter: 'Nominatif per ' + byTxt + ' · ' + tot + ' pegawai' }).then(function () {
      if (fm === 'xlsx') return ensureXlsx().then(function () {
        var wb = XLSX.utils.book_new(), rk = XLSX.utils.aoa_to_sheet([[judul], [(S.meta && S.meta.satker) || ''], ['Data per ' + (S.lay.asOf || '') + ' · dicetak ' + at], []].concat(ncRekap(G, tot)));
        rk['!cols'] = [{ wch: 44 }, { wch: 11 }, { wch: 11 }, { wch: 9 }, { wch: 11 }]; XLSX.utils.book_append_sheet(wb, rk, 'Rekap');
        var used = {};
        G.forEach(function (g) {
          var C = ncCols(g), aoa = [[g.label + ' (' + g.rows.length + ' pegawai)'], ['No'].concat(C.map(function (c) { return c[0]; }))].concat(g.rows.map(function (r, i) { return [i + 1].concat(C.map(function (c) { return c[1](r) || ''; })); }));
          var ws = XLSX.utils.aoa_to_sheet(aoa); ws['!cols'] = [{ wch: 5 }].concat(C.map(function (c) { return { wch: /Nama|Jabatan/.test(c[0]) ? 38 : /Pendidikan|Unit/.test(c[0]) ? 26 : 14 }; }));
          var nm = g.label.replace(/[\\\/\?\*\[\]:]/g, ' ').replace(/ — /, ' ').slice(0, 31), k = nm, n = 2; while (used[k]) k = nm.slice(0, 28) + ' ' + n++; used[k] = 1;
          XLSX.utils.book_append_sheet(wb, ws, k);
        });
        XLSX.writeFile(wb, 'Nominatif_per_' + (by === 'both' ? 'Status_Jenis' : by === 'status' ? 'Status' : 'Jenis_Jabatan') + '_' + dateTag() + '.xlsx'); toast('Nominatif diunduh.');
      });
      var area = clear($('printArea'));
      var wrap = h('div', { class: 'rp rp-land rp-nom' }, h('div', { class: 'rp-head' },
        h('div', {}, h('div', { class: 'rp-title', text: judul }), h('div', { class: 'rp-sub', text: (S.meta && S.meta.satker) || '' }), h('div', { class: 'rp-sub', text: tot + ' pegawai · data per ' + (S.lay.asOf || '') })),
        h('div', { class: 'rp-meta' }, h('div', { class: 'rp-conf', text: 'RAHASIA' }), h('div', { text: 'Dicetak oleh ' + by_ }), h('div', { text: at }))));
      var rk = ncRekap(G, tot);
      wrap.appendChild(h('h2', { text: 'Rekapitulasi' }));
      wrap.appendChild(h('table', { class: 'rp-rekap' }, h('thead', {}, h('tr', {}, rk[0].map(function (c) { return h('th', { text: c }); }))),
        h('tbody', {}, rk.slice(1).map(function (r, i) { return h('tr', { class: i === rk.length - 2 ? 'tot' : '' }, r.map(function (c, j) { return h('td', { class: j ? 'num' : '', text: String(c) }); })); }))));
      G.forEach(function (g) {
        var C = ncCols(g);
        wrap.appendChild(h('h2', { class: 'pb', text: g.label + ' (' + g.rows.length + ' pegawai)' }));
        wrap.appendChild(h('table', {}, h('thead', {}, h('tr', {}, ['No'].concat(C.map(function (c) { return c[0]; })).map(function (x) { return h('th', { text: x }); }))),
          h('tbody', {}, g.rows.map(function (r, i) { return h('tr', {}, [h('td', { class: 'num', text: String(i + 1) })].concat(C.map(function (c) { return h('td', { class: /NIP|TMT|Gol|Kelas|L\/P/.test(c[0]) ? 'nw' : '', text: c[1](r) || '' }); }))); }))));
      });
      wrap.appendChild(h('div', { class: 'rp-foot', text: 'RAHASIA — dokumen kepegawaian internal. Dicetak oleh ' + by_ + ', ' + at + '.' }));
      area.appendChild(wrap);
      document.body.classList.add('printing');
      var done = function () { document.body.classList.remove('printing'); clear($('printArea')); window.removeEventListener('afterprint', done); };
      window.addEventListener('afterprint', done); setTimeout(function () { window.print(); }, 150);
    }).catch(function (e) { toast(e.message); }).finally(function () { loading(false); });
  }

  /* ===================== TUGAS BELAJAR ===================== */
  var TUBEL_KAT = ['Meninggalkan tugas', 'Tidak meninggalkan tugas'];
  var TUBEL_JEN = ['D3', 'D4', 'S1', 'S2', 'S3', 'Profesi', 'Spesialis'];
  S.tubelF = '';
  function loadTubel() {
    loading(true);
    withToken('apiGetLayanan').then(function (d) { S.lay = splitPurna(d); renderTubel(); })
      .catch(function (e) { toast(e.message); }).finally(function () { loading(false); });
  }
  function tbBtn(label, fn, cls) { return h('button', { type: 'button', class: 'btn sm ' + (cls || 'ghost'), text: label, onclick: fn }); }
  function tubelRows() { return ((S.lay && S.lay.rows) || []).filter(function (r) { return r.kedBase === 'Tugas Belajar'; }); }
  function tubelLengkap(r) { return !!(r.tubel_kategori && r.tubel_mulai && r.tubel_selesai && r.no_sk_tubel && r.tubel_jenjang && r.tubel_pt); }
  function renderTubel() {
    var all = tubelRows(), f = S.tubelF, q = $('tubelCari').value.trim().toLowerCase();
    var cnt = function (fn) { return all.filter(fn).length; };
    var kp = clear($('tubelKpis'));
    var tile = function (l, v, sub, cls, ff) {
      var t = h('div', { class: 'kpi clickable', title: 'Tampilkan daftar', onclick: function () { setTubelF(ff); } }, h('div', { class: 'k-label', text: l }), h('div', { class: 'k-val', text: fmt(v) }), h('div', { class: 'k-sub ' + (cls || ''), text: sub || '' }));
      return t;
    };
    var akhir = cnt(function (r) { return r.tubelDays != null && r.tubelDays >= 0 && r.tubelDays <= 92; }), lewat = cnt(function (r) { return r.tubelDays != null && r.tubelDays < 0; });
    var kosong = cnt(function (r) { return !tubelLengkap(r); });
    append(kp, [tile('Pegawai tugas belajar', all.length, 'ASN aktif berstatus tubel', '', ''),
      tile('Meninggalkan tugas', cnt(function (r) { return r.tubel_kategori === TUBEL_KAT[0]; }), 'dibebaskan dari tugas jabatan', '', TUBEL_KAT[0]),
      tile('Tidak meninggalkan tugas', cnt(function (r) { return r.tubel_kategori === TUBEL_KAT[1]; }), 'tetap melaksanakan tugas jabatan', '', TUBEL_KAT[1]),
      tile('Berakhir ≤ 3 bulan', akhir, akhir ? 'siapkan pengaktifan kembali' : '—', akhir ? 'status-warn' : '', 'akhir'),
      tile('Sudah lewat masa tubel', lewat, lewat ? '⚠ perlu aktif kembali / perpanjangan' : '—', lewat ? 'status-warn' : '', 'lewat'),
      tile('Data belum lengkap', kosong, 'kategori, jangka waktu, SK, jenjang, atau PT', kosong ? 'status-warn' : '', 'kosong')]);
    var list = all.filter(function (r) {
      if (f && TUBEL_KAT.indexOf(f) >= 0 && r.tubel_kategori !== f) return false;
      if (f === 'akhir' && !(r.tubelDays != null && r.tubelDays >= 0 && r.tubelDays <= 92)) return false;
      if (f === 'lewat' && !(r.tubelDays != null && r.tubelDays < 0)) return false;
      if (f === 'kosong' && tubelLengkap(r)) return false;
      return !q || (r.nama + ' ' + r.nip + ' ' + (r.tubel_pt || '') + ' ' + (r.tubel_prodi || '')).toLowerCase().indexOf(q) >= 0;
    }).sort(function (a, b) { return (a.tubelDays == null ? 1e9 : a.tubelDays) - (b.tubelDays == null ? 1e9 : b.tubelDays); });
    $('tubelNote').textContent = list.length + ' dari ' + all.length + ' pegawai tugas belajar · diurutkan dari masa tubel yang paling cepat berakhir';
    var t = clear($('tblTubel'));
    append(t, h('thead', {}, h('tr', {}, ['Nama', 'Kategori', 'Pendidikan yang ditempuh', 'Jangka waktu', 'SK tugas belajar', ''].map(function (c) { return h('th', { text: c }); }))));
    var tb = h('tbody');
    if (!list.length) tb.appendChild(h('tr', {}, h('td', { colspan: 6, class: 'muted', text: all.length ? 'Tidak ada pegawai pada kriteria ini.' : 'Belum ada pegawai berstatus tugas belajar. Gunakan "+ Tambah tugas belajar".' })));
    list.forEach(function (r) {
      var dd = r.tubelDays, st = dd == null ? h('span', { class: 'st kurang', text: 'jangka waktu belum diisi' }) : dd < 0 ? h('span', { class: 'st kurang', text: '⚠ Lewat ' + (-dd) + ' hari' }) : dd <= 92 ? h('span', { class: 'st lebih', text: dd + ' hari lagi' }) : h('span', { class: 'st pas', text: Math.round(dd / 30.5) + ' bulan lagi' });
      var kat = r.tubel_kategori ? h('span', { class: 'st ' + (r.tubel_kategori === TUBEL_KAT[0] ? 'lebih' : 'pas'), text: r.tubel_kategori }) : h('span', { class: 'st kurang', text: 'belum diisi' });
      var studi = [r.tubel_jenjang, r.tubel_prodi].filter(Boolean).join(' ') || '—';
      tb.appendChild(h('tr', {}, h('td', {}, h('b', { text: r.nama }), h('div', { class: 'unit-split', text: r.nip + ' · ' + r.jabatan + (r.golongan ? ' · ' + r.golongan : '') })),
        h('td', {}, kat), h('td', {}, h('div', { text: studi }), h('div', { class: 'unit-split', text: [r.tubel_pt, r.tubel_negara].filter(Boolean).join(' · ') + (r.tubel_biaya ? ' · biaya: ' + r.tubel_biaya : '') })),
        h('td', {}, h('div', { text: r.tubel_mulai ? r.tubel_mulai + ' s.d. ' + (r.tubel_selesai || '?') : '—' }), st),
        h('td', { text: r.no_sk_tubel || '—' }),
        h('td', {}, h('div', { class: 'row' }, tbBtn('Mutakhirkan', function () { tubelForm(r); }, 'primary'), tbBtn('Aktif kembali', function () { tubelSelesai(r); })))));
    });
    t.appendChild(tb);
    document.querySelectorAll('#tubelSeg button').forEach(function (b) { b.classList.toggle('active', b.getAttribute('data-f') === f); });
  }
  function setTubelF(f) { S.tubelF = f || ''; renderTubel(); }
  document.querySelectorAll('#tubelSeg button').forEach(function (b) { b.addEventListener('click', function () { setTubelF(b.getAttribute('data-f')); }); });
  $('tubelCari').addEventListener('input', renderTubel);

  function tubelForm(r) {
    var rows = (S.lay && S.lay.rows) || [];
    var inp = function (v, o) { return h('input', Object.assign({ value: v || '' }, o || {})); };
    var full = { style: 'grid-column:1/-1' }, target = r, err = h('div', { class: 'msg err hidden' });
    var pick = null, pickInfo = h('div', { class: 'hint', style: 'grid-column:1/-1' });
    if (!r) {
      var dl = h('datalist', { id: 'dlTubelPeg' }, rows.filter(function (x) { return x.kedBase !== 'Tugas Belajar'; }).map(function (x) { return h('option', { value: x.nama + ' — ' + x.nip }); }));
      pick = inp('', { list: 'dlTubelPeg', placeholder: 'ketik nama atau NIP pegawai' });
      pick.addEventListener('change', function () {
        var v = pick.value; target = rows.filter(function (x) { return v === x.nama + ' — ' + x.nip; })[0] || null;
        pickInfo.textContent = target ? target.jabatan + (target.golongan ? ' · ' + target.golongan : '') + (target.kedBase && target.kedBase !== 'Aktif' ? ' · kedudukan saat ini: ' + target.kedBase : '') : 'Pilih pegawai dari daftar.';
      });
    }
    var x = r || {};
    var kat = x.tubel_kategori || '';
    var katBox = h('div', { class: 'kat-pick', style: 'grid-column:1/-1' }, TUBEL_KAT.map(function (k) {
      var id = 'kat' + k.length;
      var el = h('label', { class: 'kat-opt' + (kat === k ? ' on' : '') }, h('input', { type: 'radio', name: 'tubelKat', value: k, checked: kat === k ? true : null }),
        h('b', { text: k }), h('span', { class: 'hint', text: k === TUBEL_KAT[0] ? 'Dibebaskan dari tugas jabatan selama masa studi.' : 'Tetap melaksanakan tugas jabatan sambil menempuh studi.' }));
      el.addEventListener('change', function () { document.querySelectorAll('#modalCard .kat-opt').forEach(function (o) { o.classList.toggle('on', o.querySelector('input').checked); }); });
      return el;
    }));
    var jen = h('select', {}, h('option', { value: '', text: '— pilih —' }), TUBEL_JEN.map(function (j) { return h('option', { value: j, text: j }); })); jen.value = x.tubel_jenjang || '';
    var neg = h('select', {}, h('option', { value: '', text: '— pilih —' }), ['Dalam negeri', 'Luar negeri'].map(function (j) { return h('option', { value: j, text: j }); }));
    var negTxt = inp('', { maxlength: 60, placeholder: 'nama negara (untuk luar negeri)' });
    var nv = x.tubel_negara || ''; if (/^Dalam negeri/.test(nv)) neg.value = 'Dalam negeri'; else if (nv) { neg.value = 'Luar negeri'; negTxt.value = nv.replace(/^Luar negeri\s*[-–:·]?\s*/, ''); }
    var fk = { tubel_prodi: inp(x.tubel_prodi, { maxlength: 120, placeholder: 'mis. Magister Kebijakan Publik' }), tubel_pt: inp(x.tubel_pt, { maxlength: 150, placeholder: 'nama perguruan tinggi' }),
      tubel_biaya: inp(x.tubel_biaya, { maxlength: 120, placeholder: 'mis. LPDP, BPI, mandiri' }),
      tubel_mulai: inp(x.tubel_mulai, { type: 'date' }), tubel_selesai: inp(x.tubel_selesai, { type: 'date' }), no_sk_tubel: inp(x.no_sk_tubel, { maxlength: 80 }) };
    openModal([h('h3', { text: r ? 'Pemutakhiran tugas belajar' : 'Tambah pegawai tugas belajar' }), r ? h('p', { class: 'hint', text: r.nama + ' · ' + r.nip + ' · ' + r.jabatan }) : null,
      h('div', { class: 'form-2' }, pick ? [dl, h('label', full, 'Pegawai', pick), pickInfo] : null,
        h('h4', { text: 'Kategori tugas belajar' }), katBox,
        h('h4', { text: 'Pendidikan yang ditempuh' }), h('label', {}, 'Jenjang', jen), h('label', {}, 'Program studi', fk.tubel_prodi),
        h('label', full, 'Perguruan tinggi', fk.tubel_pt), h('label', {}, 'Lokasi', neg), h('label', {}, 'Negara', negTxt), h('label', full, 'Sumber biaya / beasiswa', fk.tubel_biaya),
        h('h4', { text: 'Jangka waktu & dasar' }), h('label', {}, 'Mulai', fk.tubel_mulai), h('label', {}, 'Selesai', fk.tubel_selesai), h('label', full, 'Nomor SK tugas belajar', fk.no_sk_tubel)), err,
      h('div', { class: 'row end' }, h('button', { class: 'btn ghost', text: 'Batal', onclick: closeModal }),
        h('button', { class: 'btn primary', text: 'Simpan', onclick: function () {
          if (!target) return msg(err, 'Pilih pegawai terlebih dahulu.', 'err');
          var ck = document.querySelector('#modalCard input[name=tubelKat]:checked');
          var data = { kedudukan: 'Tugas Belajar', tubel_kategori: ck ? ck.value : '', tubel_jenjang: jen.value,
            tubel_negara: neg.value === 'Luar negeri' ? 'Luar negeri' + (negTxt.value.trim() ? ' – ' + negTxt.value.trim() : '') : neg.value,
            bko_tempat: '', no_sk_bko: '', tmt_purna: '' };
          Object.keys(fk).forEach(function (k) { data[k] = fk[k].value.trim(); });
          loading(true);
          withToken('apiSaveProfil', target.id, data).then(function () { closeModal(); toast('Data tugas belajar ' + target.nama + ' tersimpan.'); laySaved(target.id); })
            .catch(function (e) { msg(err, e.message, 'err'); }).finally(function () { loading(false); });
        } }))]);
    $('modalCard').classList.add('wide');
    (pick || jen).focus();
  }
  function tubelSelesai(r) {
    confirmModal('Aktif kembali: ' + r.nama, [h('p', { text: 'Status tugas belajar ' + r.nama + ' diakhiri dan kedudukannya menjadi Aktif. Data tubel sebelumnya tetap tercatat di riwayat perubahan (lembar RIWAYAT_PROFIL).' })], 'Aktifkan kembali', function () {
      loading(true);
      withToken('apiSaveProfil', r.id, { kedudukan: 'Aktif', bko_tempat: '', no_sk_bko: '', tubel_kategori: '', tubel_mulai: '', tubel_selesai: '', no_sk_tubel: '', tmt_purna: '', tubel_jenjang: '', tubel_prodi: '', tubel_pt: '', tubel_negara: '', tubel_biaya: '' })
        .then(function () { toast(r.nama + ' aktif kembali.'); laySaved(r.id); }).catch(function (e) { toast(e.message); }).finally(function () { loading(false); });
    });
  }
  $('btnTubelAdd').addEventListener('click', function () { if (!S.lay) return toast('Data belum dimuat.'); tubelForm(null); });
  var TUBEL_COLS = [['Nama', 'nama'], ['NIP', 'nip'], ['Jabatan', 'jabatan'], ['Golongan', 'golongan'], ['Kategori', 'tubel_kategori'], ['Jenjang', 'tubel_jenjang'], ['Program studi', 'tubel_prodi'],
    ['Perguruan tinggi', 'tubel_pt'], ['Lokasi', 'tubel_negara'], ['Sumber biaya', 'tubel_biaya'], ['Mulai', 'tubel_mulai'], ['Selesai', 'tubel_selesai'], ['Nomor SK', 'no_sk_tubel']];
  $('btnTubelXlsx').addEventListener('click', function () {
    var list = tubelRows(); if (!list.length) return toast('Belum ada data tugas belajar.');
    loading(true);
    withToken('apiLogReport', 'xlsx', { names: true, filter: 'Tugas belajar · ' + list.length + ' pegawai' }).then(ensureXlsx).then(function () {
      var aoa = [['No'].concat(TUBEL_COLS.map(function (c) { return c[0]; }))].concat(list.map(function (r, i) { return [i + 1].concat(TUBEL_COLS.map(function (c) { return r[c[1]] || ''; })); }));
      var ws = XLSX.utils.aoa_to_sheet(aoa); ws['!cols'] = [{ wch: 4 }].concat(TUBEL_COLS.map(function (c) { return { wch: /Nama|Jabatan|Program|Perguruan/.test(c[0]) ? 30 : 16 }; }));
      var wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, ws, 'Tugas Belajar');
      XLSX.writeFile(wb, 'Nominatif_Tugas_Belajar_' + dateTag() + '.xlsx'); toast('Nominatif tugas belajar diunduh.');
    }).catch(function (e) { toast(e.message); }).finally(function () { loading(false); });
  });
  $('btnTubelPdf').addEventListener('click', function () {
    var list = tubelRows(); if (!list.length) return toast('Belum ada data tugas belajar.');
    var by = (S.user && (S.user.nama || S.user.username)) || '', at = new Date().toLocaleString('id-ID', { dateStyle: 'long', timeStyle: 'short' });
    loading(true);
    withToken('apiLogReport', 'pdf', { names: true, filter: 'Tugas belajar · ' + list.length + ' pegawai' }).then(function () {
      var area = clear($('printArea'));
      var wrap = h('div', { class: 'rp rp-land rp-nom' }, h('div', { class: 'rp-head' },
        h('div', {}, h('div', { class: 'rp-title', text: 'Nominatif Pegawai Tugas Belajar' }), h('div', { class: 'rp-sub', text: (S.meta && S.meta.satker) || '' }),
          h('div', { class: 'rp-sub', text: list.length + ' pegawai · ' + TUBEL_KAT.map(function (k) { return k + ': ' + list.filter(function (r) { return r.tubel_kategori === k; }).length; }).join(' · ') })),
        h('div', { class: 'rp-meta' }, h('div', { class: 'rp-conf', text: 'RAHASIA' }), h('div', { text: 'Dicetak oleh ' + by }), h('div', { text: at }))));
      TUBEL_KAT.concat(['']).forEach(function (k) {
        var sub = list.filter(function (r) { return (r.tubel_kategori || '') === k; }); if (!sub.length) return;
        wrap.appendChild(h('h2', { text: (k || 'Kategori belum diisi') + ' (' + sub.length + ')' }));
        wrap.appendChild(h('table', {}, h('thead', {}, h('tr', {}, ['No'].concat(TUBEL_COLS.filter(function (c) { return c[1] !== 'tubel_kategori'; }).map(function (c) { return c[0]; })).map(function (x) { return h('th', { text: x }); }))),
          h('tbody', {}, sub.map(function (r, i) { return h('tr', {}, [h('td', { text: String(i + 1) })].concat(TUBEL_COLS.filter(function (c) { return c[1] !== 'tubel_kategori'; }).map(function (c) { return h('td', { class: /mulai|selesai|nip/.test(c[1]) ? 'nw' : '', text: r[c[1]] || '' }); }))); }))));
      });
      wrap.appendChild(h('div', { class: 'rp-foot', text: 'RAHASIA — dokumen kepegawaian internal. Dicetak oleh ' + by + ', ' + at + '.' }));
      area.appendChild(wrap);
      document.body.classList.add('printing');
      var done = function () { document.body.classList.remove('printing'); clear($('printArea')); window.removeEventListener('afterprint', done); };
      window.addEventListener('afterprint', done); setTimeout(function () { window.print(); }, 150);
    }).catch(function (e) { toast(e.message); }).finally(function () { loading(false); });
  });

  /* ===================== ANALISIS BEBAN KERJA ===================== */
  var BK_TU = 'Subbagian Tata Usaha';
  /** Libur nasional & cuti bersama per tahun (SKB 3 Menteri) untuk menghitung jam kerja efektif. */
  var BK_KALENDER = {
    2026: { dasar: 'SKB Menteri Agama Nomor 1497 Tahun 2025, Menteri Ketenagakerjaan Nomor 2 Tahun 2025, dan Menteri PANRB Nomor 5 Tahun 2025',
      libur: [['2026-01-01', 'Tahun Baru 2026 Masehi'], ['2026-01-16', 'Isra Mikraj Nabi Muhammad SAW'], ['2026-02-17', 'Tahun Baru Imlek 2577 Kongzili'], ['2026-03-19', 'Hari Suci Nyepi (Tahun Baru Saka 1948)'],
        ['2026-03-21', 'Idulfitri 1447 H'], ['2026-03-22', 'Idulfitri 1447 H'], ['2026-04-03', 'Wafat Yesus Kristus'], ['2026-04-05', 'Kebangkitan Yesus Kristus (Paskah)'], ['2026-05-01', 'Hari Buruh Internasional'],
        ['2026-05-14', 'Kenaikan Yesus Kristus'], ['2026-05-27', 'Iduladha 1447 H'], ['2026-05-31', 'Hari Raya Waisak 2570 BE'], ['2026-06-01', 'Hari Lahir Pancasila'], ['2026-06-16', '1 Muharam Tahun Baru Islam 1448 H'],
        ['2026-08-17', 'Proklamasi Kemerdekaan RI'], ['2026-08-25', 'Maulid Nabi Muhammad SAW'], ['2026-12-25', 'Kelahiran Yesus Kristus']],
      cuti: [['2026-02-16', 'Tahun Baru Imlek 2577 Kongzili'], ['2026-03-18', 'Hari Suci Nyepi (Tahun Baru Saka 1948)'], ['2026-03-20', 'Idulfitri 1447 H'], ['2026-03-23', 'Idulfitri 1447 H'],
        ['2026-03-24', 'Idulfitri 1447 H'], ['2026-05-15', 'Kenaikan Yesus Kristus'], ['2026-05-28', 'Iduladha 1447 H'], ['2026-12-24', 'Kelahiran Yesus Kristus']] }
  };
  var BK_HARI = ['Minggu', 'Senin', 'Selasa', 'Rabu', 'Kamis', 'Jumat', 'Sabtu'];
  function bkParseD(s) { var p = s.split('-'); return new Date(Number(p[0]), Number(p[1]) - 1, Number(p[2])); }
  /** Jam kerja efektif setahun = (hari Senin–Jumat − libur nasional & cuti bersama pada hari kerja − pengurang lain) × jam kerja per hari × (100% − waktu luang). */
  function bkJamKalender(m) {
    var th = Number(m.tahun_kal) || 2026, kal = BK_KALENDER[th]; if (!kal) return null;
    var hari = 0, weekend = 0, d = new Date(th, 0, 1);
    while (d.getFullYear() === th) { hari++; if (d.getDay() === 0 || d.getDay() === 6) weekend++; d.setDate(d.getDate() + 1); }
    var wd = function (x) { var g = bkParseD(x[0]).getDay(); return g !== 0 && g !== 6; };
    var liburWD = kal.libur.filter(wd), cutiWD = kal.cuti.filter(wd), lain = bkNum(m.cuti_lain);
    var hk = hari - weekend - liburWD.length - cutiWD.length - lain, jh = bkNum(m.jam_hari) || 7.5, al = bkNum(m.allowance);
    return { tahun: th, kal: kal, hari: hari, weekend: weekend, senJum: hari - weekend, libur: kal.libur.length, liburWD: liburWD.length, liburWE: kal.libur.length - liburWD.length,
      cuti: kal.cuti.length, cutiWD: cutiWD.length, lain: lain, hariKerja: hk, jamHari: jh, jamFormal: hk * jh, allowance: al, jamEfektif: Math.round(hk * jh * (100 - al) / 100), jamEfHari: jh * (100 - al) / 100 };
  }
  function bkJamEf(m) { if (m.jam_mode !== 'manual') { var k = bkJamKalender(m); if (k) return { jam: k.jamEfektif, kal: k }; } return { jam: bkNum(m.jam_efektif) || 1250, kal: null }; }
  var BK_CHARTS = [];
  S.bkView = 'ringkas';
  function loadBeban() {
    loading(true);
    Promise.all([withToken('apiGetTimKerja'), withToken('apiGetBebanKerja'), withToken('apiGetPetaJabatan').catch(function () { return null; })]).then(function (res) {
      var t = res[0]; t.rows = t.rows.filter(function (r) { return !r.purna; });
      S.bkTim = t; S.bk = res[1]; S.bkPeta = res[2]; renderBeban();
    }).catch(function (e) { toast(e.message); }).finally(function () { loading(false); });
  }
  function bkNorm(v) {
    return String(v || '').toLowerCase().replace(/\brpl\b/g, 'rekognisi pembelajaran lampau').replace(/&/g, ' dan ')
      .replace(/[^a-z\s]/g, ' ').replace(/\b(pj|penanggung|jawab|fungsi|tim|kerja|subbagian|dan|di|serta|the|mahasiswa)\b/g, ' ').replace(/\s+/g, ' ').trim();
  }
  /** Daftar unit analisis dari Tim Kerja: tiap PJ pada tim substansi + Subbagian Tata Usaha (satu unit). */
  function bkUnits() {
    var rows = S.bkTim.rows, units = [], um = {};
    var add = function (tim, sub) {
      var k = tim + '|' + sub; if (um[k]) return um[k];
      var u = um[k] = { key: k, tim: tim, sub: sub, tu: tim === BK_TU, nama: sub ? sub.replace(/^PJ /, '') : tim, rows: [], items: [] }; units.push(u); return u;
    };
    rows.forEach(function (r) {
      if (r.tim === BK_TU) add(BK_TU, '').rows.push(r);
      else if (r.sub) add(r.tim, r.sub).rows.push(r);
    });
    return { list: units, map: um };
  }
  function bkMatch(units, pj, tim) {
    var t = bkNorm(pj); if (!t) return null;
    if (/tata usaha/i.test(pj) || /tata usaha/i.test(tim || '')) return units.filter(function (u) { return u.tu; })[0] || null;
    var a = t.split(' '), best = null, bs = 0;
    units.forEach(function (u) {
      if (u.tu) return;
      var b = bkNorm(u.sub).split(' '), inter = a.filter(function (w) { return b.indexOf(w) >= 0; }).length;
      var sc = inter / (new Set(a.concat(b))).size;
      if (sc > bs) { bs = sc; best = u; }
    });
    return bs >= 0.45 ? best : null;
  }
  function bkEfektif(r) { return !/^Tugas Belajar \(meninggalkan/i.test(r.kedudukan || '') && !/^BKO/i.test(r.kedudukan || ''); }
  function bkNum(v) { var x = Number(v); return isFinite(x) ? x : 0; }
  function bkRp(v) { return 'Rp' + fmt(Math.round(v)); }
  function bkJuta(v) { return fmt(v / 1e6, 1); }
  function bkMiliar(v) { return fmt(v / 1e9, 2) + ' M'; }
  /* ---------- Penaksir jam kerja ABK (norma waktu × volume) ---------- */
  var BK_JENIS = {
    banpem: { label: 'Bantuan pemerintah', vol: 'penerima bantuan' },
    bimtek: { label: 'Bimtek / workshop / pembinaan', vol: 'lembaga/peserta binaan' },
    ajang: { label: 'Ajang / kompetisi mahasiswa', vol: 'peserta binaan' },
    layanan: { label: 'Layanan administrasi (permohonan)', vol: 'permohonan' },
    regulasi: { label: 'Penyusunan regulasi / kebijakan', vol: 'rancangan' },
    tu: { label: 'Layanan dukungan manajemen (rutin)', vol: 'bulan' },
    manual: { label: 'Rincian manual', vol: '' }
  };
  /** Fungsi pada Subbagian Tata Usaha; tahapan TU dipetakan ke fungsi (eksplisit r[4] atau dari kata kunci). */
  var BK_FUNGSI = [['perencanaan', 'Perencanaan', /perencanaan/i], ['keuangan', 'Keuangan', /keuangan/i], ['kepegawaian', 'Kepegawaian dan Tata Laksana', /kepegawaian|tata laksana/i],
    ['bmnrt', 'Barang Milik Negara dan Rumah Tangga', /barang milik|rumah tangga|bmn/i], ['arsip', 'Kearsipan dan Persuratan', /arsip|persuratan/i]];
  function bkFungsiTahap(r) {
    if (r[4] && BK_FUNGSI.some(function (f) { return f[0] === r[4]; })) return r[4];
    var n = String(r[0] || '').toLowerCase();
    if (/arsip|surat|naskah|agenda|disposisi|tata persuratan|srikandi|pimpinan/.test(n)) return 'arsip';
    if (/gaji|spm|kas|bendahara|laporan keuangan|lpj|perjalanan|pembayaran|pajak|rekonsiliasi|tunjangan kinerja/.test(n)) return 'keuangan';
    if (/rumah tangga|kendaraan|pengemudi|kebersihan|pemeliharaan|bmn|penghapusan|ruang rapat|keamanan/.test(n)) return 'bmnrt';
    if (/sop|proses bisnis|zona integritas|reformasi|pengawasan|akuntabilitas|pelayanan publik|budaya kerja|kepegawaian|presensi|skp|kinerja pegawai|kompetensi|organisasi/.test(n)) return 'kepegawaian';
    if (/revisi|anggaran|monitoring|lakin|laporan kinerja|rka|renja|kak|rab|perencanaan|data/.test(n)) return 'perencanaan';
    return '';
  }
  function bkAkronim(t) { var m = String(t || '').match(/\([A-Z][^()]{1,30}\)/g); return m ? m.length : 0; }
  function bkDetectJenis(it, isTu) {
    var t = (it.ro + ' ' + it.program + ' ' + it.kegiatan).toLowerCase();
    if (isTu) return 'tu';
    if (/peraturan|perpres|rancangan|ratifikasi/.test(t) && !/bantuan/.test(t)) return 'regulasi';
    if (/layanan administrasi|legalisir|penomoran ijazah/.test(t)) return 'layanan';
    if (/ajang|kontes|kompetisi|lomba|olimpiade|university games|berprestasi/.test(t)) return 'ajang';
    if (/bantuan pemerintah|banpem|pemberian bantuan|hibah|pendanaan|ppk ormawa|penguatan kapasitas organisasi/.test(t)) return 'banpem';
    return 'bimtek';
  }
  /** Volume dasar dari target; target kosong (RO dibagi beberapa PJ) = target RO × porsi pagu baris ini. */
  function bkVolTarget(it, items) {
    var t = bkNum(it.target);
    if (t) return { v: t, sat: it.satuan || '', est: false };
    var sib = items.filter(function (x) { return x.kode_ro === it.kode_ro && x.ro === it.ro; }), base = sib.filter(function (x) { return bkNum(x.target); })[0];
    if (!base) return { v: 0, sat: '', est: true };
    var tot = sib.reduce(function (a, x) { return a + bkNum(x.pagu); }, 0) || 1;
    return { v: Math.max(1, Math.round(bkNum(base.target) * bkNum(it.pagu) / tot)), sat: base.satuan || '', est: true };
  }
  /** Rincian tahapan: [nama, norma jam, volume, satuan volume]. Norma adalah estimasi awal dan dapat diubah. */
  function bkEstimasi(it, items, isTu) {
    var j = bkDetectJenis(it, isTu), T = bkVolTarget(it, items), t = (it.ro + ' ' + it.program + ' ' + it.kegiatan).toLowerCase(), R = [], note = [];
    var lembaga = /lembaga/i.test(T.sat), orang = /orang/i.test(T.sat), jml = bkNum(it.jml_kegiatan) || 1;
    if (T.est && T.v) note.push('volume diperkirakan dari target RO × porsi pagu');
    if (j === 'banpem') {
      var per = /magang|atlet|mobility|aims/.test(t) ? 1 : /sertifikasi|uji kompetensi/.test(t) ? 50 : /ormawa|organisasi kemahasiswaan/.test(t) ? 15 : 5;
      var pen = lembaga ? T.v : orang ? Math.max(1, Math.round(T.v / per)) : Math.max(1, T.v);
      if (orang && per > 1) note.push('penerima = target orang ÷ ' + per + ' (perkiraan ' + (per === 50 ? 'lembaga penyelenggara' : per === 15 ? 'tim ormawa' : 'tim/proposal') + ')');
      R = [['Penyusunan pedoman/juknis, SK tim pelaksana & reviewer', 120, 1, 'kegiatan'], ['Sosialisasi & pengelolaan pendaftaran', 60, 1, 'kegiatan'],
        ['Seleksi administrasi & substansi (termasuk pengusul tidak lolos)', 2, pen, 'penerima'], ['Penetapan penerima, SK & perjanjian', 1, pen, 'penerima'], ['Penetapan & perjanjian (koordinasi)', 40, 1, 'kegiatan'],
        ['Penyaluran dana (verifikasi rekening, SPM)', 0.5, pen, 'penerima'], ['Monitoring & evaluasi pelaksanaan', 1.5, pen, 'penerima'], ['Monev (perencanaan & rekap)', 40, 1, 'kegiatan'],
        ['Verifikasi laporan/LPJ penerima', 1, pen, 'penerima'], ['Laporan akhir kegiatan', 40, 1, 'kegiatan']];
      if (/bimtek|bimbingan teknis|workshop|pelatihan|pembinaan/.test(t)) R.push(['Bimtek/workshop pendukung (per angkatan)', 152, 2, 'angkatan']);
      if (/sistem informasi|simkatmawa|spada|sistem perizinan|pengembangan sistem/.test(t)) R.push(['Pengelolaan & pengembangan sistem informasi', 240, 1, 'tahun']);
    } else if (j === 'bimtek') {
      var peserta = Math.max(1, T.v || 40), angk = Math.max(1, Math.ceil(peserta / (lembaga ? 40 : 50)));
      R = [['Perencanaan & penyusunan KAK/TOR, materi', 40, 1, 'program'], ['Persiapan angkatan (undangan, narasumber, akomodasi)', 40, angk, 'angkatan'],
        ['Pelaksanaan (3 hari × 8 jam × 3 orang)', 72, angk, 'angkatan'], ['Pertanggungjawaban keuangan & laporan angkatan', 40, angk, 'angkatan'],
        ['Pendampingan/tindak lanjut peserta binaan', 2, peserta, lembaga ? 'lembaga' : 'peserta'], ['Laporan akhir', 24, 1, 'program']];
      if (/penyusunan|standar|instrumen|pedoman|kurikulum/.test(t)) R.push(['Penyusunan standar/pedoman/instrumen', 160, 1, 'dokumen']);
      if (/tracer|evaluasi data|pelaporan/.test(t)) R.push(['Pengolahan & evaluasi data pelaporan', 1, peserta, lembaga ? 'lembaga' : 'peserta']);
    } else if (j === 'ajang') {
      var aj = bkAkronim(it.kegiatan) || jml, ps = Math.max(0, T.v);
      R = [['Penyusunan pedoman, juri & panitia (per ajang)', 80, aj, 'ajang'], ['Pendaftaran & seleksi tahap awal (per ajang)', 120, aj, 'ajang'],
        ['Pelaksanaan final (5 hari × 8 jam × 4 orang, per ajang)', 160, aj, 'ajang'], ['Penetapan pemenang & penghargaan (per ajang)', 40, aj, 'ajang'],
        ['Laporan & pertanggungjawaban (per ajang)', 60, aj, 'ajang'], ['Pembinaan/administrasi peserta', 1, ps, 'peserta']];
      if (aj !== jml) note.push('jumlah ajang dihitung dari singkatan di uraian (' + aj + ')');
    } else if (j === 'layanan') {
      R = [['Verifikasi & proses permohonan layanan', 0.4, Math.max(1, T.v), 'permohonan'], ['Pengelolaan sistem, SOP & koordinasi per jenis layanan', 160, jml, 'jenis layanan'],
        ['Penanganan pengaduan & konsultasi', 0.05, Math.max(1, T.v), 'permohonan'], ['Pelaporan layanan (bulanan)', 8, 12, 'bulan']];
    } else if (j === 'regulasi') {
      var big = /perpres|peraturan presiden|peraturan pemerintah|undang/.test(t);
      R = [['Kajian & penyusunan naskah', big ? 300 : 200, Math.max(1, T.v || 1), 'rancangan'], ['Rapat pembahasan & harmonisasi', big ? 260 : 160, Math.max(1, T.v || 1), 'rancangan'],
        ['Konsultasi publik / pemangku kepentingan', 80, Math.max(1, T.v || 1), 'rancangan'], ['Finalisasi & proses penetapan', big ? 160 : 80, Math.max(1, T.v || 1), 'rancangan']];
    } else if (j === 'tu') {
      var k = it.kode_ro || '';
      if (/perkantoran/.test(t)) R = [['Pengelolaan gaji & tunjangan', 40, 12, 'bulan', 'keuangan'], ['Pengadaan & SPM belanja operasional', 80, 12, 'bulan', 'keuangan'], ['Pengelolaan kas & bendahara', 60, 12, 'bulan', 'keuangan'], ['Operasional rumah tangga kantor', 80, 12, 'bulan', 'bmnrt']];
      else if (/layanan umum/.test(t)) R = [['Pengalihan & penghapusan BMN', 200, 1, 'tahun', 'bmnrt'], ['Pengelolaan arsip aktif & inaktif', 60, 12, 'bulan', 'arsip'], ['Alih media arsip', 160, 1, 'tahun', 'arsip'], ['Penilaian & pemusnahan arsip', 120, 1, 'tahun', 'arsip']];
      else if (/organisasi|tata kelola/.test(t)) R = [['Penataan SOP & proses bisnis', 160, 1, 'tahun'], ['Zona Integritas & reformasi birokrasi', 400, 1, 'tahun'], ['Pengawasan & akuntabilitas', 120, 1, 'tahun'], ['Pelayanan publik & budaya kerja', 200, 1, 'tahun']];
      else if (/layanan bmn/.test(t)) R = [['Penatausahaan BMN', 30, 12, 'bulan']];
      else if (/pemantauan|evaluasi program|anggaran/.test(t)) R = [['Revisi program & anggaran', 40, 6, 'revisi'], ['Monitoring program, anggaran & kinerja', 40, 12, 'bulan'], ['Penyusunan laporan kinerja (LAKIN)', 120, 1, 'dokumen'], ['Penyusunan RKA/Renja', 200, 1, 'dokumen']];
      else if (/manajemen keuangan|laporan keuangan/.test(t)) R = [['Penyusunan laporan keuangan, LPJ & BMN', 24, Math.max(1, T.v || 12), 'dokumen']];
      else R = [['Pelaksanaan layanan rutin', 80, 12, 'bulan']];
    }
    var jam = Math.round(R.reduce(function (a, r) { return a + r[1] * r[2]; }, 0));
    return { jenis: j, tahap: R, jam: jam, catatan: note.join('; '), jml: j === 'ajang' ? (bkAkronim(it.kegiatan) || jml) : jml };
  }
  /** Tugas rutin Subbagian TU di luar RO (estimasi awal; volume perlu disesuaikan dengan data riil agenda surat, SAKTI, dsb.). */
  function bkNonRoTU(nPeg) {
    var hk = (S.bkA && S.bkA.jamKal) ? S.bkA.jamKal.hariKerja : 240;
    return [
      ['arsip', 'Persuratan, kearsipan & layanan pimpinan', [['Pencatatan, agenda & distribusi surat masuk', 0.25, 3000, 'surat'], ['Penyusunan, penomoran & pengiriman surat keluar', 0.5, 1500, 'surat'],
        ['Pengelolaan agenda & disposisi pimpinan', 2, hk, 'hari kerja'], ['Pengelolaan tata naskah dinas (aplikasi persuratan)', 16, 12, 'bulan']]],
      ['kepegawaian', 'Layanan kepegawaian & tata laksana', [['Layanan administrasi kepegawaian (KP, KGB, cuti, mutasi, SK)', 6, nPeg, 'pegawai'], ['Pengelolaan presensi & tunjangan kinerja', 24, 12, 'bulan'],
        ['Pengelolaan kinerja pegawai (SKP)', 2, nPeg, 'pegawai'], ['Pengembangan kompetensi & data kepegawaian', 120, 1, 'tahun']]],
      ['keuangan', 'Layanan administrasi keuangan rutin', [['Verifikasi & pembayaran perjalanan dinas', 1.5, 1200, 'SPPD'], ['Verifikasi & pembayaran kegiatan (SPP/SPM LS)', 2, 600, 'SPM'],
        ['Rekonsiliasi & pelaporan bulanan', 24, 12, 'bulan'], ['Administrasi perpajakan', 16, 12, 'bulan']]],
      ['bmnrt', 'Layanan rumah tangga & kendaraan dinas', [['Layanan pengemudi kendaraan dinas', 6, hk * 2, 'hari-kendaraan'], ['Layanan ruang rapat & konsumsi', 1, 400, 'kegiatan'],
        ['Kebersihan & pemeliharaan ruang kantor', 6, hk * 2, 'hari-petugas'], ['Pemeliharaan sarana & prasarana', 16, 12, 'bulan']]],
      ['perencanaan', 'Pendampingan perencanaan & data kinerja', [['Pendampingan penyusunan KAK/RAB unit', 4, 27, 'RO'], ['Pengelolaan data & dasbor kinerja', 20, 12, 'bulan'],
        ['Rapat koordinasi perencanaan & evaluasi', 8, 24, 'rapat']]]
    ];
  }
  function bkCompute() {
    var d = S.bk, m = d.meta, U = bkUnits(), unmapped = [];
    d.items.forEach(function (it) {
      var u = U.map[it.unit_tim + '|' + it.unit_sub] || (it.unit_tim === BK_TU ? U.map[BK_TU + '|'] : null);
      if (!u && it.unit_tim && it.unit_sub === '' ) u = null;
      if (!u) { var g = bkMatch(U.list, it.pj_file, it.tim_file); if (g) u = g; }
      it._unit = u ? u.key : '';
      if (u) u.items.push(it); else unmapped.push(it);
    });
    var JE = bkJamEf(m), wp = bkNum(m.w_pagu), wk = bkNum(m.w_keg), jamEf = JE.jam, hi = bkNum(m.batas_tinggi) || 1.2, lo = bkNum(m.batas_rendah) || 0.8;
    U.list.forEach(function (u) {
      u.n = u.rows.length; u.ef = u.rows.filter(bkEfektif).length;
      u.pjNama = (u.rows.filter(function (r) { return r.peran === 'Penanggung Jawab' || r.peran === 'Kepala Subbagian'; })[0] || {}).nama || '';
      u.pns = u.rows.filter(function (r) { return r.status === 'PNS'; }).length; u.pppk = u.rows.filter(function (r) { return r.status === 'PPPK'; }).length; u.ad = u.n - u.pns - u.pppk;
      u.nRO = u.items.length; u.nKeg = u.items.reduce(function (a, it) { return a + (bkNum(it.jml_kegiatan) || 1); }, 0);
      u.skor = u.items.reduce(function (a, it) { return a + (bkNum(it.bobot) || 2) * (bkNum(it.jml_kegiatan) || 1); }, 0);
      u.pagu = u.items.reduce(function (a, it) { return a + bkNum(it.pagu); }, 0);
      u.jam = u.items.reduce(function (a, it) { return a + bkNum(it.jam_kerja); }, 0);
      u.jamItems = u.items.filter(function (it) { return bkNum(it.jam_kerja) > 0; }).length;
      u.paguPP = u.ef ? u.pagu / u.ef : 0; u.skorPP = u.ef ? u.skor / u.ef : 0;
      u.kebutuhan = u.jam ? u.jam / jamEf : null;
    });
    var subs = U.list.filter(function (u) { return !u.tu; }), basis = subs.filter(function (u) { return u.ef > 0; });
    var avgP = basis.length ? basis.reduce(function (a, u) { return a + u.paguPP; }, 0) / basis.length : 0;
    var avgS = basis.length ? basis.reduce(function (a, u) { return a + u.skorPP; }, 0) / basis.length : 0;
    subs.forEach(function (u) {
      if (!u.ef) { u.indeks = null; u.status = 'Tanpa pegawai efektif'; return; }
      if (!u.nRO) { u.indeks = 0; u.status = 'Belum ada kegiatan'; return; }
      u.iP = avgP ? u.paguPP / avgP : 0; u.iS = avgS ? u.skorPP / avgS : 0;
      u.indeks = (wp * u.iP + wk * u.iS) / ((wp + wk) || 1);
      u.status = u.indeks >= hi ? 'Tinggi' : u.indeks <= lo ? 'Rendah' : 'Seimbang';
    });
    return { units: U.list, subs: subs, tu: U.list.filter(function (u) { return u.tu; })[0] || null, unmapped: unmapped, avgP: avgP, avgS: avgS, hi: hi, lo: lo, wp: wp, wk: wk, jamEf: jamEf, jamKal: JE.kal };
  }
  function bkStatusChip(u) {
    var cls = u.status === 'Tinggi' ? 'kurang' : u.status === 'Seimbang' ? 'pas' : u.status === 'Rendah' ? 'lebih' : 'muted';
    return h('span', { class: 'st ' + cls, text: (u.status === 'Tinggi' ? '▲ ' : u.status === 'Rendah' ? '▼ ' : '') + u.status });
  }
  function renderBeban() {
    var d = S.bk, m = d.meta, A = S.bkA = bkCompute(); bkAbkCompute(A); A.tuF = bkTuCompute(A); A.jab = bkJabCompute(A);
    $('bkDasar').textContent = (m.dasar ? 'Dasar: ' + m.dasar : 'Belum ada sebaran program — impor file sebaran program dan pengampu substansi.') + (m.tahun ? ' · Tahun anggaran ' + m.tahun : '') +
      ' · Anggota PJ mengikuti Tim Kerja (tersinkron dengan Daftar Nominatif).';
    ['btnBkSet', 'btnBkImport', 'btnBkAdd'].forEach(function (id) { show($(id), !!d.canEdit); });
    var mp = clear($('bkMap')); show(mp, A.unmapped.length > 0);
    if (A.unmapped.length) append(mp, [h('span', { text: '⚠ ' + A.unmapped.length + ' kegiatan belum terpetakan ke penanggung jawab di Tim Kerja: ' + A.unmapped.map(function (i) { return i.kode_ro + ' (' + (i.pj_file || '—') + ')'; }).join(', ') + '. ' }),
      d.canEdit ? h('button', { type: 'button', class: 'btn warn sm', text: 'Petakan', onclick: function () { bkForm(A.unmapped[0]); } }) : null]);
    var totPagu = d.items.reduce(function (a, it) { return a + bkNum(it.pagu); }, 0), subPagu = A.subs.reduce(function (a, u) { return a + u.pagu; }, 0);
    var kp = clear($('bkKpis')), tile = function (l, v, sub, cls) { return h('div', { class: 'kpi' }, h('div', { class: 'k-label', text: l }), h('div', { class: 'k-val', text: v }), h('div', { class: 'k-sub ' + (cls || ''), text: sub || '' })); };
    var nT = A.subs.filter(function (u) { return u.status === 'Tinggi'; }).length, nR = A.subs.filter(function (u) { return u.status === 'Rendah'; }).length;
    append(kp, [tile('Total pagu', bkMiliar(totPagu), 'substansi ' + bkMiliar(subPagu) + ' · TU ' + bkMiliar(totPagu - subPagu)),
      tile('Rincian output / kegiatan', fmt(d.items.length) + ' / ' + fmt(A.units.reduce(function (a, u) { return a + u.nKeg; }, 0)), 'baris RO · jumlah kegiatan'),
      tile('PJ substansi', fmt(A.subs.length), fmt(A.subs.reduce(function (a, u) { return a + u.ef; }, 0)) + ' pegawai efektif'),
      tile('Beban tinggi', fmt(nT), 'indeks ≥ ' + fmt(A.hi, 2), nT ? 'status-warn' : ''), tile('Beban rendah', fmt(nR), 'indeks ≤ ' + fmt(A.lo, 2))]);
    document.querySelectorAll('#bkSeg button').forEach(function (b) { b.classList.toggle('active', b.getAttribute('data-v') === S.bkView); });
    ['ringkas', 'grafik', 'kegiatan', 'abk', 'resume', 'penataan', 'peta', 'jenis', 'metode'].forEach(function (v) { show($('bk' + v.charAt(0).toUpperCase() + v.slice(1)), S.bkView === v); });
    if (S.bkView === 'resume') renderBkResume(A);
    if (S.bkView === 'penataan') renderBkPenataan(A);
    if (S.bkView === 'peta') renderBkPeta(A);
    if (S.bkView === 'jenis') renderBkJenis(A);
    if (S.bkView === 'ringkas') renderBkRingkas(A);
    if (S.bkView === 'grafik') renderBkCharts(A);
    if (S.bkView === 'kegiatan') renderBkKegiatan(A);
    if (S.bkView === 'abk') renderBkAbk(A);
    if (S.bkView === 'metode') renderBkMetode(A);
  }
  document.querySelectorAll('#bkSeg button').forEach(function (b) { b.addEventListener('click', function () { S.bkView = b.getAttribute('data-v'); renderBeban(); }); });
  function renderBkRingkas(A) {
    $('bkRingkasNote').textContent = 'Indeks 1,00 = rata-rata PJ substansi. Bobot: anggaran ' + A.wp + '% · kegiatan ' + A.wk + '%. Pegawai efektif = anggota tanpa tugas belajar meninggalkan tugas dan BKO. Klik baris untuk rincian.';
    var cols = ['Tim', 'Penanggung jawab substansi', 'Anggota (efektif)', 'RO / kegiatan', 'Pagu', 'Porsi', 'Pagu / pegawai (juta)', 'Skor / pegawai', 'Indeks', 'Status'];
    var subPagu = A.subs.reduce(function (a, u) { return a + u.pagu; }, 0);
    var t = clear($('tblBk'));
    append(t, h('thead', {}, h('tr', {}, cols.map(function (c, i) { return h('th', { class: i >= 2 && i <= 8 ? 'num' : '', text: c }); }))));
    var tb = h('tbody'), lastTim = '';
    A.subs.slice().sort(function (a, b) { return a.tim.localeCompare(b.tim) || ((b.indeks || 0) - (a.indeks || 0)); }).forEach(function (u) {
      tb.appendChild(h('tr', { class: 'nom-row', onclick: function () { bkDetail(u); } },
        h('td', { class: 'muted', text: u.tim === lastTim ? '' : u.tim.replace(/^Tim Kerja /, '') }),
        h('td', {}, h('b', { text: u.nama }), h('div', { class: 'unit-split', text: u.pjNama ? 'PJ: ' + u.pjNama : 'PJ belum ditetapkan' })),
        h('td', { class: 'num', text: u.n + (u.ef !== u.n ? ' (' + u.ef + ')' : '') }), h('td', { class: 'num nw', text: u.nRO + ' / ' + u.nKeg }),
        h('td', { class: 'num nw', text: bkMiliar(u.pagu) }), h('td', { class: 'num', text: pctTxt(pct(u.pagu, subPagu)) }),
        h('td', { class: 'num', text: bkJuta(u.paguPP) }), h('td', { class: 'num', title: 'Skor ' + fmt(u.skor) + ' ÷ ' + u.ef + ' pegawai', text: fmt(u.skorPP, 1) }),
        h('td', { class: 'num' }, u.indeks == null ? '—' : h('div', { class: 'bk-bar' }, h('span', { style: 'width:' + Math.round(Math.min(48, (u.indeks || 0) / 2.5 * 48)) + 'px', class: 'bk-' + (u.status === 'Tinggi' ? 't' : u.status === 'Rendah' ? 'r' : 's') }), h('b', { text: fmt(u.indeks, 2) }))),
        h('td', {}, bkStatusChip(u))));
      lastTim = u.tim;
    });
    t.appendChild(tb);
    // TU
    var tu = A.tu, t2 = clear($('tblBkTu'));
    append(t2, h('thead', {}, h('tr', {}, ['Unit', 'Anggota (efektif)', 'RO', 'Kegiatan', 'Skor', 'Pagu', 'Skor / pegawai', 'Rincian output'].map(function (c, i) { return h('th', { class: i && i < 7 ? 'num' : '', text: c }); }))));
    if (tu) t2.appendChild(h('tbody', {}, h('tr', { class: 'nom-row', onclick: function () { bkDetail(tu); } }, h('td', {}, h('b', { text: tu.nama }), h('div', { class: 'unit-split', text: tu.pjNama ? 'Kasubbag: ' + tu.pjNama : '' })),
      h('td', { class: 'num', text: tu.n + (tu.ef !== tu.n ? ' (' + tu.ef + ')' : '') }), h('td', { class: 'num', text: tu.nRO }), h('td', { class: 'num', text: tu.nKeg }), h('td', { class: 'num', text: fmt(tu.skor) }),
      h('td', { class: 'num nw', text: bkMiliar(tu.pagu) }), h('td', { class: 'num', text: fmt(tu.skorPP, 1) }), h('td', { class: 'wraptxt', text: tu.items.map(function (i) { return i.kode_ro + ' ' + i.ro; }).join('; ') }))));
    bkRekom(A);
  }
  function bkRekom(A) {
    var box = clear($('bkRekom')), out = [];
    var tinggi = A.subs.filter(function (u) { return u.status === 'Tinggi'; }).sort(function (a, b) { return b.indeks - a.indeks; });
    var rendah = A.subs.filter(function (u) { return u.status === 'Rendah'; }).sort(function (a, b) { return a.indeks - b.indeks; });
    var usedDonor = {};
    tinggi.forEach(function (u) {
      var pool = rendah.filter(function (r) { return !usedDonor[r.key]; }); if (!pool.length) pool = rendah;
      var donor = pool.filter(function (r) { return r.tim === u.tim; })[0] || pool[0]; if (donor) usedDonor[donor.key] = 1;
      var drv = u.iP >= u.iS ? 'Terutama karena pagu per pegawai (' + bkJuta(u.paguPP) + ' juta, ' + fmt(u.iP, 2) + '× rata-rata)' : 'Terutama karena skor kegiatan per pegawai (' + fmt(u.skorPP, 1) + ', ' + fmt(u.iS, 2) + '× rata-rata)';
      var tambah = Math.max(1, Math.ceil(u.ef * u.indeks - u.ef));
      out.push(h('li', {}, h('b', { text: u.nama + ' — beban tinggi (indeks ' + fmt(u.indeks, 2) + '). ' }), drv + ' dengan ' + u.ef + ' pegawai efektif. ' +
        'Secara proporsional, beban ini setara ±' + tambah + ' pegawai di atas jumlah saat ini. Pertimbangkan penguatan' + (donor ? ', misalnya penugasan sebagian anggota dari ' + donor.nama + ' (indeks ' + fmt(donor.indeks, 2) + (donor.tim === u.tim ? ', satu tim kerja' : ', ' + donor.tim) + ')' : '') + ', atau dukungan pegawai alih daya/pengelola kegiatan.'));
    });
    rendah.forEach(function (u) { out.push(h('li', {}, h('b', { text: u.nama + ' — beban rendah (indeks ' + fmt(u.indeks, 2) + '). ' }), u.ef + ' pegawai efektif menangani ' + u.nRO + ' RO / ' + u.nKeg + ' kegiatan (' + bkMiliar(u.pagu) + '). Dapat menjadi sumber penguatan PJ dengan beban tinggi atau diberi penugasan tambahan.')); });
    A.subs.filter(function (u) { return u.status === 'Belum ada kegiatan'; }).forEach(function (u) { out.push(h('li', {}, h('b', { text: u.nama + ': ' }), 'belum ada program/kegiatan yang dipetakan.')); });
    A.subs.filter(function (u) { return u.ef < u.n; }).forEach(function (u) { out.push(h('li', {}, h('b', { text: u.nama + ': ' }), (u.n - u.ef) + ' anggota sedang tugas belajar (meninggalkan tugas) atau BKO, sehingga tidak dihitung sebagai pegawai efektif.')); });
    if (!out.length) out.push(h('li', { text: 'Sebaran beban kerja antar-PJ substansi relatif seimbang (semua indeks di antara ' + fmt(A.lo, 2) + ' dan ' + fmt(A.hi, 2) + ').' }));
    box.appendChild(h('ul', { class: 'bk-rekom' }, out));
    box.appendChild(h('div', { class: 'hint', text: 'Rekomendasi bersifat indikatif dari pagu dan bobot kegiatan; pastikan dengan kondisi riil (kompleksitas, sasaran, jadwal) sebelum menjadi dasar penataan tim kerja.' }));
  }
  function bkRincTitle(it) { try { var r = JSON.parse(it.rincian_jam || 'null'); return r ? (BK_JENIS[r.j] || BK_JENIS.manual).label + '\n' + r.t.map(function (x) { return '• ' + x[0] + ': ' + x[1] + ' jam × ' + x[2] + ' ' + x[3]; }).join('\n') : ''; } catch (e) { return ''; } }
  function bkDetail(u) {
    var dash = function (v) { return v === '' || v == null ? '—' : v; };
    openModal([h('h3', { text: u.nama }), h('p', { class: 'hint', text: u.tim + (u.pjNama ? ' · ' + (u.tu ? 'Kasubbag' : 'PJ') + ': ' + u.pjNama : '') }),
      h('div', { class: 'kpis kpis-sm' }, [['Anggota', u.n + (u.ef !== u.n ? ' (' + u.ef + ' efektif)' : '')], ['RO / kegiatan', u.nRO + ' / ' + u.nKeg], ['Pagu', bkMiliar(u.pagu)], ['Indeks', u.indeks == null || u.tu ? '—' : fmt(u.indeks, 2)]].map(function (x) { return h('div', { class: 'kpi' }, h('div', { class: 'k-label', text: x[0] }), h('div', { class: 'k-val', text: x[1] })); })),
      h('h4', { text: 'Program / kegiatan' }),
      u.items.length ? h('table', { class: 'tbl' }, h('thead', {}, h('tr', {}, ['Kode RO', 'Program', 'Target', 'Pagu', 'Bobot × kegiatan', 'Jam kerja/tahun', ''].map(function (c) { return h('th', { text: c }); }))),
        h('tbody', {}, u.items.map(function (it) {
          return h('tr', {}, h('td', { class: 'nw', text: it.kode_ro }), h('td', { class: 'wraptxt' }, h('b', { text: it.program || it.ro }), h('div', { class: 'unit-split', text: it.kegiatan })),
            h('td', { class: 'nw', text: it.target ? fmt(bkNum(it.target)) + ' ' + it.satuan : '—' }), h('td', { class: 'num nw', text: bkRp(bkNum(it.pagu)) }), h('td', { class: 'num', text: dash(it.bobot) + ' × ' + dash(it.jml_kegiatan) }),
            h('td', { class: 'num', title: bkRincTitle(it), text: it.jam_kerja ? fmt(bkNum(it.jam_kerja)) + ' (' + fmt(bkNum(it.jam_kerja) / S.bkA.jamEf, 2) + ' peg.)' : '—' }),
            h('td', {}, S.bk.canEdit ? h('button', { type: 'button', class: 'btn ghost sm', text: 'Ubah', onclick: function () { bkForm(it); } }) : null));
        }))) : h('p', { class: 'muted', text: 'Belum ada kegiatan.' }),
      h('h4', { text: 'Anggota (dari Tim Kerja)' }),
      h('table', { class: 'tbl' }, h('thead', {}, h('tr', {}, ['Nama', 'Peran', 'Status', 'Keterangan'].map(function (c) { return h('th', { text: c }); }))),
        h('tbody', {}, u.rows.map(function (r) { return h('tr', {}, h('td', {}, h('b', { text: r.nama }), h('div', { class: 'unit-split', text: r.jabatan + (u.tu && r.sub ? ' · ' + r.sub : '') })), h('td', { text: r.peran }), h('td', { text: r.status }), h('td', {}, bkEfektif(r) ? (r.kedudukan || '') : h('span', { class: 'st muted', text: (r.kedudukan || '') + ' — tidak dihitung' }))); }))),
      h('div', { class: 'row end' }, h('button', { class: 'btn primary', text: 'Tutup', onclick: closeModal }))]);
    $('modalCard').classList.add('wide', 'xwide');
  }
  var BK_COL = { t: '#E8730C', s: '#0069F6', r: '#9AA3AE' };
  function bkBarChart(boxId, units, valFn, opts) {
    var box = clear($(boxId)); box.style.height = Math.max(200, units.length * 36 + 60) + 'px';
    var cv = h('canvas', { role: 'img', 'aria-label': opts.aria }); box.appendChild(cv);
    var o = baseOpts(true); o.scales.x.ticks.precision = undefined; o.plugins.legend = { display: false };
    var mx = opts.maxLabel || 44; o.scales.y.ticks.callback = function (v) { var l = String(units[v].nama); return l.length > mx ? l.slice(0, mx - 1) + '…' : l; };
    o.layout = { padding: { top: opts.ref ? 16 : 4, right: 16 } };
    o.plugins.tooltip.callbacks.title = function (it) { return units[it[0].dataIndex].nama; };
    o.plugins.tooltip.callbacks.label = function (ctx) { return opts.tip(units[ctx.dataIndex]); };
    if (opts.ref) {
      o.plugins.refLine = { x: opts.ref };
    }
    var ch = new Chart(cv, { type: 'bar', options: o, plugins: [VALUE_LABELS, BK_REF], data: { labels: units.map(function (u) { return u.nama; }), datasets: [{
      data: units.map(valFn), backgroundColor: units.map(function (u) { return opts.colorByStatus ? BK_COL[u.status === 'Tinggi' ? 't' : u.status === 'Rendah' ? 'r' : 's'] : BK_COL.s; }),
      borderRadius: 4, borderSkipped: 'start', maxBarThickness: 22 }] } });
    BK_CHARTS.push(ch);
  }
  var BK_REF = { id: 'bkRef', afterDatasetsDraw: function (chart) {
    var r = chart.options.plugins.refLine; if (!r || r.x == null) return;
    var x = chart.scales.x.getPixelForValue(r.x), a = chart.chartArea, c = chart.ctx;
    c.save(); c.strokeStyle = '#0F0F0F'; c.setLineDash([4, 4]); c.lineWidth = 1; c.beginPath(); c.moveTo(x, a.top); c.lineTo(x, a.bottom); c.stroke();
    c.setLineDash([]); c.fillStyle = '#0F0F0F'; c.font = '600 11px ' + FONT; c.textAlign = 'center'; c.fillText('rata-rata 1,00', x, a.top - 4); c.restore();
  } };
  function renderBkCharts(A) {
    BK_CHARTS.forEach(function (c) { try { c.destroy(); } catch (e) {} }); BK_CHARTS = [];
    var us = A.subs.filter(function (u) { return u.indeks != null; }).sort(function (a, b) { return b.indeks - a.indeks; });
    $('bkChart1Note').textContent = 'Garis putus-putus = rata-rata PJ substansi (1,00). Indeks ≥ ' + fmt(A.hi, 2) + ' = beban tinggi, ≤ ' + fmt(A.lo, 2) + ' = beban rendah.';
    append(clear($('bkLegend1')), [['t', 'Beban tinggi'], ['s', 'Seimbang'], ['r', 'Beban rendah']].map(function (x) { return h('span', {}, h('i', { class: 'lg-dot', style: 'background:' + BK_COL[x[0]] }), ' ' + x[1]); }));
    bkBarChart('bkChart1', us, function (u) { return Math.round(u.indeks * 100) / 100; }, { aria: 'Indeks beban kerja per PJ', colorByStatus: true, ref: 1, tip: function (u) { return 'Indeks ' + fmt(u.indeks, 2) + ' · ' + u.status + ' · ' + u.ef + ' pegawai efektif'; } });
    var u2 = A.subs.slice().sort(function (a, b) { return b.paguPP - a.paguPP; });
    bkBarChart('bkChart2', u2, function (u) { return Math.round(u.paguPP / 1e5) / 10; }, { aria: 'Pagu per pegawai', maxLabel: 30, tip: function (u) { return bkJuta(u.paguPP) + ' juta per pegawai · pagu ' + bkMiliar(u.pagu) + ' · ' + u.ef + ' pegawai'; } });
    var u3 = A.subs.slice().sort(function (a, b) { return b.skorPP - a.skorPP; });
    bkBarChart('bkChart3', u3, function (u) { return Math.round(u.skorPP * 10) / 10; }, { aria: 'Skor kegiatan per pegawai', maxLabel: 30, tip: function (u) { return 'Skor ' + fmt(u.skorPP, 1) + ' per pegawai · ' + u.nKeg + ' kegiatan · ' + u.ef + ' pegawai'; } });
  }
  function bkUnitOptions(sel, cur, withAll) {
    var A = S.bkA; clear(sel);
    if (withAll) sel.appendChild(h('option', { value: '', text: 'Semua penanggung jawab' }));
    else sel.appendChild(h('option', { value: '', text: '— belum dipetakan —' }));
    var tims = {}; A.units.forEach(function (u) { (tims[u.tim] = tims[u.tim] || []).push(u); });
    Object.keys(tims).forEach(function (t) { sel.appendChild(h('optgroup', { label: t }, tims[t].map(function (u) { return h('option', { value: u.key, text: u.nama }); }))); });
    if (withAll) sel.appendChild(h('option', { value: '__none', text: '⚠ Belum dipetakan' }));
    sel.value = cur || '';
  }
  function renderBkKegiatan(A) {
    var sel = $('bkFUnit'), cur = sel.value; bkUnitOptions(sel, cur, true);
    var q = $('bkCari').value.trim().toLowerCase(), f = sel.value, items = S.bk.items.filter(function (it) {
      if (f === '__none' ? it._unit : f && it._unit !== f) return false;
      return !q || (it.kode_ro + ' ' + it.ro + ' ' + it.program + ' ' + it.kegiatan + ' ' + it.pj_file).toLowerCase().indexOf(q) >= 0;
    });
    var tot = items.reduce(function (a, it) { return a + bkNum(it.pagu); }, 0);
    $('bkKegNote').textContent = items.length + ' baris · pagu ' + bkRp(tot);
    var um = {}; A.units.forEach(function (u) { um[u.key] = u; });
    var t = clear($('tblBkKeg'));
    append(t, h('thead', {}, h('tr', {}, ['Kode RO', 'Rincian output / program / kegiatan', 'Target', 'Pagu', 'Penanggung jawab', 'Bobot', 'Kegiatan', 'Jam kerja', ''].map(function (c, i) { return h('th', { class: i === 3 || (i >= 5 && i <= 7) ? 'num' : '', text: c }); }))));
    t.appendChild(h('tbody', {}, items.length ? items.map(function (it) {
      var u = um[it._unit];
      return h('tr', {}, h('td', { class: 'nw', text: it.kode_ro }), h('td', { class: 'wraptxt' }, h('div', { class: 'unit-split', text: it.ro }), h('b', { text: it.program }), h('div', { class: 'hint', text: it.kegiatan })),
        h('td', { class: 'nw', text: it.target ? fmt(bkNum(it.target)) + ' ' + it.satuan : '—' }), h('td', { class: 'num nw', text: bkRp(bkNum(it.pagu)) }),
        h('td', {}, u ? [h('b', { text: u.nama }), h('div', { class: 'unit-split', text: u.tim })] : h('span', { class: 'st kurang', text: 'Belum dipetakan: ' + (it.pj_file || '—') })),
        h('td', { class: 'num', text: it.bobot }), h('td', { class: 'num', text: it.jml_kegiatan }), h('td', { class: 'num', title: bkRincTitle(it) }, it.jam_kerja ? [fmt(bkNum(it.jam_kerja)), h('div', { class: 'unit-split', text: it.rincian_jam ? (function () { try { return (BK_JENIS[JSON.parse(it.rincian_jam).j] || BK_JENIS.manual).label; } catch (e) { return ''; } })() : 'manual' })] : '—'),
        h('td', {}, S.bk.canEdit ? h('div', { class: 'row' }, h('button', { type: 'button', class: 'btn ghost sm', text: 'Ubah', onclick: function () { bkForm(it); } }),
          h('button', { type: 'button', class: 'btn ghost sm', text: 'Hapus', onclick: function () { confirmModal('Hapus kegiatan', [h('p', { text: it.kode_ro + ' — ' + (it.program || it.ro) })], 'Hapus', function () { loading(true); withToken('apiDeleteBebanItem', it.id).then(function () { toast('Kegiatan dihapus.'); loadBeban(); }).catch(function (e) { toast(e.message); }).finally(function () { loading(false); }); }); } })) : null));
    }) : h('tr', {}, h('td', { colspan: 9, class: 'muted', text: S.bk.items.length ? 'Tidak ada kegiatan sesuai filter.' : 'Belum ada data. Gunakan "Impor sebaran program".' }))));
  }
  $('bkCari').addEventListener('input', function () { renderBkKegiatan(S.bkA); });
  $('bkFUnit').addEventListener('change', function () { renderBkKegiatan(S.bkA); });
  function renderBkJam(A) {
    var box = clear($('bkJamCard')), k = A.jamKal, m = S.bk.meta;
    if (!k) {
      append(box, [h('h3', { style: 'margin-top:0', text: 'Jam kerja efektif: ' + fmt(A.jamEf) + ' jam/tahun' }),
        h('p', { class: 'hint', text: m.jam_mode === 'manual' ? 'Ditetapkan manual melalui Pengaturan analisis.' : 'Kalender libur nasional dan cuti bersama tahun ' + m.tahun_kal + ' belum tersedia; memakai nilai manual.' })]);
      return;
    }
    var row = function (l, v, cls) { return h('tr', { class: cls || '' }, h('td', { text: l }), h('td', { class: 'num', text: v })); };
    var lst = function (arr, cut) {
      return h('table', { class: 'tbl' }, h('thead', {}, h('tr', {}, ['Tanggal', 'Hari', 'Keterangan', ''].map(function (c) { return h('th', { text: c }); }))),
        h('tbody', {}, arr.map(function (x) { var dt = bkParseD(x[0]), g = dt.getDay(), we = g === 0 || g === 6;
          return h('tr', { class: we ? 'muted' : '' }, h('td', { class: 'nw', text: dt.toLocaleDateString('id-ID', { day: 'numeric', month: 'long', year: 'numeric' }) }), h('td', { text: BK_HARI[g] }), h('td', { text: x[1] }),
            h('td', {}, we ? h('span', { class: 'st muted', text: 'akhir pekan — tidak mengurangi' }) : h('span', { class: 'st lebih', text: cut })));
        })));
    };
    append(box, [h('div', { class: 'card-h' }, h('div', {}, h('h3', { style: 'margin:0', text: 'Jam kerja efektif tahun ' + k.tahun + ': ' + fmt(k.jamEfektif) + ' jam' }),
        h('div', { class: 'hint', text: 'Dasar libur nasional dan cuti bersama: ' + k.kal.dasar + '. Jam kerja ' + fmt(k.jamHari, 1) + ' jam/hari (37,5 jam/minggu, 5 hari kerja); waktu luang (allowance) ' + fmt(k.allowance) + '% sesuai pedoman ABK.' }))),
      h('div', { class: 'grid2' },
        h('table', { class: 'tbl bk-jam' }, h('tbody', {},
          row('Jumlah hari dalam setahun', fmt(k.hari) + ' hari'), row('Sabtu dan Minggu', '− ' + fmt(k.weekend) + ' hari'), row('Hari Senin–Jumat', fmt(k.senJum) + ' hari', 'sub'),
          row('Libur nasional pada hari kerja (' + k.liburWD + ' dari ' + k.libur + '; ' + k.liburWE + ' jatuh pada akhir pekan)', '− ' + fmt(k.liburWD) + ' hari'),
          row('Cuti bersama pada hari kerja', '− ' + fmt(k.cutiWD) + ' hari'), k.lain ? row('Pengurang lain (mis. cuti tahunan)', '− ' + fmt(k.lain) + ' hari') : null,
          row('Hari kerja efektif', fmt(k.hariKerja) + ' hari', 'sub'), row('× jam kerja per hari', fmt(k.jamHari, 1) + ' jam'), row('Jam kerja formal setahun', fmt(k.jamFormal) + ' jam', 'sub'),
          row('− waktu luang (allowance) ' + fmt(k.allowance) + '%', '− ' + fmt(k.jamFormal - k.jamEfektif) + ' jam'),
          row('Jam kerja efektif setahun', fmt(k.jamEfektif) + ' jam', 'tot'), row('(setara jam kerja efektif per hari)', fmt(k.jamEfHari, 2) + ' jam'))),
        h('div', {}, h('p', { class: 'hint', style: 'margin-top:0', text: 'Pembanding: pedoman ABK memakai 1.250 jam/tahun (235 hari × 5,3 jam). Nilai tahun ' + k.tahun + ' dipakai untuk menghitung kebutuhan pegawai di bawah dan dapat diganti di Pengaturan analisis.' }),
          h('details', {}, h('summary', { text: 'Daftar ' + k.libur + ' libur nasional ' + k.tahun }), lst(k.kal.libur, 'mengurangi 1 hari')),
          h('details', {}, h('summary', { text: 'Daftar ' + k.cuti + ' cuti bersama ' + k.tahun }), lst(k.kal.cuti, 'mengurangi 1 hari'))))]);
  }
  function renderBkAbk(A) {
    renderBkJam(A);
    show($('btnBkEstimasi'), !!S.bk.canEdit && S.bk.items.length > 0);
    var subs = A.subs, tu = A.tu, wJam = A.units.reduce(function (a, u) { return a + u.jamItems; }, 0), nIt = S.bk.items.length;
    var totJ = subs.reduce(function (a, u) { return a + u.jam; }, 0), totE = subs.reduce(function (a, u) { return a + u.ef; }, 0);

    $('bkAbkNote').textContent = 'Kebutuhan pegawai = Σ jam kerja kegiatan ÷ ' + fmt(A.jamEf) + ' jam kerja efektif. Proporsi ideal = porsi jam kerja PJ dari total PJ substansi; alokasi ideal = proporsi ideal × ' + totE + ' pegawai efektif PJ substansi saat ini. ' + wJam + ' dari ' + nIt + ' kegiatan sudah berestimasi jam.';
    var w = clear($('bkAbkWarn')), totKeb = totJ / A.jamEf;
    show(w, wJam > 0);
    if (wJam) append(w, [h('b', { text: 'Cara membaca: ' }), 'jam kerja dihitung dari kegiatan RO (norma waktu × volume). Tugas di luar RO — persuratan, rapat koordinasi, layanan rutin, penugasan pimpinan — belum terhitung, sehingga kebutuhan absolut PJ substansi (' + fmt(totKeb, 1) + ' pegawai) lebih kecil dari pegawai efektif (' + totE + '). Gunakan ',
      h('b', { text: 'proporsi ideal dan alokasi ideal' }), ' untuk menilai pemerataan antar-PJ. Norma waktu adalah estimasi awal dan perlu divalidasi PJ.']);
    var t = clear($('tblBkAbk'));
    var cols = ['Unit', 'Σ jam/tahun', 'Kebutuhan ABK', 'Pegawai efektif', 'Proporsi ideal', 'Proporsi eksisting', 'Alokasi ideal*', 'Selisih', 'Keterangan'];
    append(t, h('thead', {}, h('tr', {}, cols.map(function (c, i) { return h('th', { class: (i && i < 8 ? 'num ' : '') + (i ? 'nw' : ''), text: c }); }))));
    var tb = h('tbody'), pp = function (v) { return pctTxt(v * 100); };
    subs.slice().sort(function (a, b) { return a.tim.localeCompare(b.tim) || (b.jam - a.jam); }).forEach(function (u) {
      var parsial = u.jamItems < u.nRO, sel = u.selAlok;
      var ket = !u.jam ? 'Belum ada estimasi' : parsial ? 'Estimasi ' + u.jamItems + '/' + u.nRO + ' kegiatan' : sel < -0.5 ? '▲ Tambah ±' + fmt(Math.abs(sel), 1) : sel > 0.5 ? '▼ Alihkan ±' + fmt(sel, 1) : 'Proporsional';
      tb.appendChild(h('tr', { class: 'nom-row', onclick: function () { bkDetail(u); } }, h('td', { class: 'bk-unit' }, h('b', { text: u.nama }), h('div', { class: 'unit-split', text: u.tim })),
        h('td', { class: 'num', text: u.jam ? fmt(u.jam) : '—' }), h('td', { class: 'num', text: u.jam ? fmt(u.kebutuhan, 1) : '—' }),
        h('td', { class: 'num', text: u.ef }), h('td', { class: 'num', text: u.jam ? pp(u.pIdeal) : '—' }), h('td', { class: 'num', text: pp(u.pEks) }),
        h('td', { class: 'num', text: u.jam ? fmt(u.alokasi, 1) : '—' }), h('td', { class: 'num', text: u.jam ? (sel > 0 ? '+' : '') + fmt(sel, 1) : '—' }),
        h('td', { class: 'nw' }, h('span', { class: 'st ' + (!u.jam || parsial ? 'muted' : sel < -0.5 ? 'kurang' : sel > 0.5 ? 'lebih' : 'pas'), text: ket }))));
    });
    tb.appendChild(h('tr', { class: 'tr-total' }, h('td', {}, h('b', { text: 'Total PJ substansi' })),
      h('td', { class: 'num', text: fmt(totJ) }), h('td', { class: 'num', text: fmt(totKeb, 1) }), h('td', { class: 'num', text: totE }), h('td', { class: 'num', text: '100%' }), h('td', { class: 'num', text: '100%' }), h('td', { class: 'num', text: totE }), h('td'), h('td')));
    if (tu) {
      var tk = tu.kebutuhan, ts = tk == null ? null : tu.ef - tk;
      tb.appendChild(h('tr', { class: 'nom-row', onclick: function () { bkDetail(tu); } }, h('td', { class: 'bk-unit' }, h('b', { text: tu.nama }), h('div', { class: 'unit-split', text: 'Dukungan manajemen — dinilai terpisah' })),
        h('td', { class: 'num', text: tu.jam ? fmt(tu.jam) : '—' }), h('td', { class: 'num', text: tk == null ? '—' : fmt(tk, 1) }), h('td', { class: 'num', text: tu.ef }),
        h('td', { class: 'num', text: '—' }), h('td', { class: 'num', text: '—' }), h('td', { class: 'num', text: '—' }), h('td', { class: 'num', text: ts == null ? '—' : (ts > 0 ? '+' : '') + fmt(ts, 1) }),
        h('td', { class: 'nw' }, h('span', { class: 'st muted', title: 'Persuratan, kepegawaian, protokol, layanan pimpinan, pengemudi, dan pramubakti belum dihitung', text: tk == null ? 'Belum ada estimasi' : !tu.items.some(function (it) { return it.kode_ro === 'NON-RO'; }) ? 'Non-RO belum dihitung' : ts < -0.5 ? '▲ Kurang ±' + fmt(-ts, 1) + ' (ABK)' : ts > 0.5 ? 'Rincian per fungsi di bawah' : 'Sesuai' }))));
    }
    t.appendChild(tb);
    t.appendChild(h('tfoot', {}, h('tr', {}, h('td', { colspan: 9, class: 'hint', text: '* Alokasi ideal = proporsi ideal × jumlah pegawai efektif PJ substansi saat ini (jumlah total tetap, hanya penyebaran yang berubah). Klik baris untuk rincian jam per kegiatan.' }))));
    renderBkAbkCharts(A, subs);
    renderBkTu(A);
  }
  /** Proporsi & alokasi ideal PJ substansi (Σ jam PJ ÷ Σ jam semua PJ × pegawai efektif PJ saat ini). */
  function bkAbkCompute(A) {
    var subs = A.subs, totJ = subs.reduce(function (a, u) { return a + u.jam; }, 0), totE = subs.reduce(function (a, u) { return a + u.ef; }, 0);
    subs.forEach(function (u) { u.pIdeal = totJ ? u.jam / totJ : 0; u.pEks = totE ? u.ef / totE : 0; u.alokasi = u.pIdeal * totE; u.selAlok = u.ef - u.alokasi; });
    A.subTotJ = totJ; A.subTotE = totE;
  }
  /** Subbagian TU per fungsi: jam tiap tahapan dipetakan ke fungsi; alokasi ideal dalam TU. */
  function bkTuCompute(A) {
    var tu = A.tu; if (!tu) return { F: [], lain: 0, lainT: [], kas: [], totJ: 0, totE: 0 };
    var F = BK_FUNGSI.map(function (f) {
      var rows = tu.rows.filter(function (r) { return f[2].test(r.sub || ''); });
      return { key: f[0], nama: f[1], rows: rows, n: rows.length, ef: rows.filter(bkEfektif).length, jam: 0, tahap: [] };
    }), fm = {}, lain = 0, lainT = [];
    F.forEach(function (f) { fm[f.key] = f; });
    tu.items.forEach(function (it) {
      var r = null; try { r = JSON.parse(it.rincian_jam || 'null'); } catch (e) { r = null; }
      if (!r) { if (bkNum(it.jam_kerja)) { lain += bkNum(it.jam_kerja); lainT.push(it.kode_ro + ' (tanpa rincian)'); } return; }
      r.t.forEach(function (x) { var k = bkFungsiTahap(x), j = bkNum(x[1]) * bkNum(x[2]); if (fm[k]) { fm[k].jam += j; fm[k].tahap.push([it.kode_ro].concat(x)); } else { lain += j; lainT.push(x[0]); } });
    });
    var kas = tu.rows.filter(function (r) { return !r.sub; }), totJ = F.reduce(function (a, f) { return a + f.jam; }, 0), totE = F.reduce(function (a, f) { return a + f.ef; }, 0);
    F.forEach(function (f) { f.keb = f.jam / A.jamEf; f.pIdeal = totJ ? f.jam / totJ : 0; f.pEks = totE ? f.ef / totE : 0; f.alokasi = f.pIdeal * totE; f.sel = f.ef - f.alokasi; f.selKeb = f.ef - f.keb; });
    return { F: F, lain: lain, lainT: lainT, kas: kas, totJ: totJ, totE: totE, nonRo: tu.items.some(function (it) { return it.kode_ro === 'NON-RO'; }) };
  }
  var BK_JF_RE = /\b(ahli (pertama|muda|madya|utama)|terampil|mahir|penyelia|pemula)\b/i;
  function bkJabKey(v) {
    return String(v || '').toLowerCase().replace(/\bkasubdit\b/g, 'kepala subdirektorat').replace(/\bkasubbag\b/g, 'kepala subbagian').replace(/\bkabag\b/g, 'kepala bagian')
      .replace(/[^a-z0-9 ]/g, ' ').replace(/\s+/g, ' ').trim();
  }
  var BK_STRUK_RE = /^(direktur|kepala (subdirektorat|subbagian|bagian|seksi)|kasubdit|kasubbag|kabag)\b/i;
  /** Per jabatan: formasi (K) & eksisting (B) peta jabatan dibandingkan alokasi ideal ABK.
   *  Alokasi ideal unit (PJ substansi / fungsi TU) dibagi ke jabatan sesuai porsi jabatan di unit itu (pegawai efektif). */
  function bkJabCompute(A) {
    var P = S.bkPeta, pRows = P && P.rows ? P.rows : [], byKey = {}, byNama = {};
    pRows.forEach(function (r) { byKey[bkJabKey(r.nama)] = r; (r.pegawai || []).forEach(function (p) { byNama[normNamaC(p.nama)] = r; }); });
    var J = {}, order = [], get = function (key, nama, jenis, kelas, pr) {
      if (!J[key]) { J[key] = { key: key, nama: nama, jenis: jenis, kelas: kelas, k: pr ? pr.k : null, b: pr ? pr.b : null, peta: !!pr, n: 0, ef: 0, alok: 0, units: {} }; order.push(key); }
      return J[key];
    };
    var addUnit = function (rows, alokasi, unitNama) {
      var ef = rows.filter(bkEfektif), nEf = ef.length;
      rows.forEach(function (r) {
        var pr = null, jenis;
        if (r.status === 'Alih Daya') { jenis = 'Alih daya'; }
        else {
          pr = byNama[normNamaC(r.nama)] || byKey[bkJabKey(r.jabatan)] || null;
          if (pr && pr.kelompok !== 'Struktural' && (BK_STRUK_RE.test(r.jabatan || '') || /^(kepala|direktur)/i.test(r.peran || ''))) pr = byKey[bkJabKey(r.jabatan)] || null;
          jenis = pr ? (pr.kelompok || pr.jenis) : BK_STRUK_RE.test(r.jabatan || '') || /^(kepala sub|direktur)/i.test(r.peran || '') ? 'Struktural' : (BK_JF_RE.test(r.jabatan) ? 'Fungsional' : 'Pelaksana');
        }
        var key = jenis === 'Alih daya' ? 'alih daya|' + bkJabKey(r.jabatan) : pr ? bkJabKey(pr.nama) : bkJabKey(r.jabatan) || 'tanpa jabatan';
        var j = get(key, jenis === 'Alih daya' ? (r.jabatan || 'Tenaga alih daya') : pr ? pr.nama : (r.jabatan || 'Tanpa jabatan'), jenis, pr ? pr.kelas : (r.kelas || ''), pr);
        j.n++; j.units[unitNama] = (j.units[unitNama] || 0) + 1;
        if (bkEfektif(r)) { j.ef++; if (alokasi != null && nEf) j.alok += alokasi / nEf; }
      });
    };
    A.subs.forEach(function (u) { addUnit(u.rows, u.jam ? u.alokasi : null, u.nama); });
    if (A.tuF) { A.tuF.F.forEach(function (f) { addUnit(f.rows, f.jam ? f.alokasi : null, 'TU · ' + f.nama); }); addUnit(A.tuF.kas, A.tuF.kas.filter(bkEfektif).length, 'TU · Kepala Subbagian'); }
    var ket = {}; (S.bkTim ? S.bkTim.rows : []).forEach(function (r) { if (r.tim !== BK_TU && !r.sub) (ket[r.tim] = ket[r.tim] || []).push(r); });
    Object.keys(ket).forEach(function (t) { addUnit(ket[t], ket[t].filter(bkEfektif).length, t.replace(/^Tim Kerja /, '') + ' (ketua/koordinator)'); });
    // Pimpinan (Direktur) tidak tercantum di tim kerja, tetapi termasuk jabatan struktural
    var pim = (S.bkTim && S.bkTim.pimpinan || []).map(function (p) { return { nama: p.nama, jabatan: p.jabatan || 'Direktur', status: 'PNS', peran: 'Direktur', kedudukan: '' }; });
    if (pim.length) addUnit(pim, pim.length, 'Pimpinan');
    var list = order.map(function (k) { return J[k]; });
    list.forEach(function (j) {
      j.selPeta = j.k == null ? null : (j.b == null ? j.ef : j.b) - j.k; j.selAbk = j.ef - j.alok;
      var pk = j.selPeta != null && j.selPeta < 0, pl = j.selPeta != null && j.selPeta > 0, ak = j.selAbk < -0.5, al = j.selAbk > 0.5;
      j.kuadran = j.jenis === 'Alih daya' ? 'alihdaya' : j.k == null ? 'luarpeta' : pk && ak ? 'prioritas' : pk && !ak ? 'tunda' : !pk && ak ? 'beban' : pl && al ? 'lebih' : 'sesuai';
    });
    var G = ['Struktural', 'Fungsional', 'Pelaksana', 'Alih daya'];
    list.sort(function (a, b) { return G.indexOf(a.jenis) - G.indexOf(b.jenis) || (Number(b.kelas) || 0) - (Number(a.kelas) || 0) || a.nama.localeCompare(b.nama); });
    // jabatan di peta yang belum ada pemangkunya di tim kerja
    pRows.forEach(function (r) { var k = bkJabKey(r.nama); if (!J[k] && r.kelompok !== 'Struktural' && r.k > 0) list.push({ key: k, nama: r.nama, jenis: r.kelompok || r.jenis, kelas: r.kelas, k: r.k, b: r.b, peta: true, n: 0, ef: 0, alok: 0, units: {}, selPeta: r.b - r.k, selAbk: 0, kuadran: 'kosong' }); });
    list.sort(function (a, b) { return G.indexOf(a.jenis) - G.indexOf(b.jenis) || (Number(b.kelas) || 0) - (Number(a.kelas) || 0) || a.nama.localeCompare(b.nama); });
    return { list: list, petaOk: !!pRows.length, basis: P ? P.basis : '' };
  }
  function normNamaC(v) { return String(v || '').split(',')[0].toLowerCase().replace(/\b(prof|dr|drs|dra|ir|hj|h)\.\s*/g, '').replace(/[^a-z\s]/g, ' ').replace(/\s+/g, ' ').trim(); }
  var BK_KUADRAN = {
    prioritas: ['Prioritas pemenuhan', 'kurang', 'Kurang dari formasi peta jabatan dan beban kerja di atas alokasi pegawai'],
    tunda: ['Kurang dari formasi', 'lebih', 'Kurang dari formasi peta jabatan; beban kerja ABK saat ini masih tertangani (tidak mendesak)'],
    beban: ['Beban tinggi', 'kurang', 'Formasi terpenuhi, tetapi beban kerja melebihi alokasi — pertimbangkan redistribusi atau penambahan formasi'],
    lebih: ['Melebihi formasi & beban', 'lebih', 'Melebihi formasi dan beban kerja di bawah alokasi — kandidat redistribusi'],
    sesuai: ['Sesuai', 'pas', 'Formasi dan beban kerja seimbang'],
    luarpeta: ['Di luar peta jabatan', 'muted', 'Jabatan tidak tercantum di peta jabatan'],
    kosong: ['Formasi belum terisi', 'kurang', 'Ada formasi di peta jabatan tetapi belum ada pemangku di tim kerja'],
    alihdaya: ['Alih daya', 'muted', 'Tenaga alih daya tidak termasuk peta jabatan ASN']
  };
  function renderBkPeta(A) {
    var J = A.jab, box = clear($('bkPetaBody'));
    if (!J.petaOk) { box.appendChild(h('p', { class: 'muted', text: 'Data peta jabatan tidak dapat dimuat untuk akun ini.' })); return; }
    var asn = J.list.filter(function (j) { return j.jenis !== 'Alih daya'; }), sum = function (arr, f) { return arr.reduce(function (a, j) { return a + (Number(f(j)) || 0); }, 0); };
    var kT = sum(asn.filter(function (j) { return j.k != null; }), function (j) { return j.k; }), bT = sum(asn.filter(function (j) { return j.k != null; }), function (j) { return j.b; });
    var efT = sum(asn, function (j) { return j.ef; }), alT = sum(asn, function (j) { return j.alok; });
    var cnt = function (q) { return J.list.filter(function (j) { return j.kuadran === q; }).length; };
    append(box, [h('div', { class: 'card-h' }, h('div', {}, h('h3', { style: 'margin:0', text: 'Perbandingan analisis beban kerja dengan peta jabatan' }),
        h('div', { class: 'hint', text: 'Peta jabatan: formasi (K) dan eksisting (B) ' + (J.basis === 'update' ? 'terupdate (Kepmen 181/M/KEP/2026 + persetujuan formasi)' : 'sesuai Kepmen 181/M/KEP/2026') + '. ABK: alokasi ideal pegawai per jabatan = alokasi ideal unit (PJ substansi / fungsi TU) × porsi jabatan di unit tersebut. Struktural dan jabatan tanpa beban terukur tidak dialokasikan ulang.' }))),
      h('div', { class: 'kpis kpis-sm' }, [['Formasi peta (K)', fmt(kT)], ['Eksisting peta (B)', fmt(bT)], ['Selisih peta (B − K)', (bT - kT > 0 ? '+' : '') + fmt(bT - kT)], ['ASN efektif (tim kerja + pimpinan)', fmt(efT)],
        ['Prioritas pemenuhan', fmt(cnt('prioritas')) + ' jabatan'], ['Kandidat redistribusi', fmt(cnt('lebih')) + ' jabatan']].map(function (x) { return h('div', { class: 'kpi' }, h('div', { class: 'k-label', text: x[0] }), h('div', { class: 'k-val', text: x[1] })); })),
      h('div', { class: 'bk-legend-q' }, ['prioritas', 'beban', 'tunda', 'lebih', 'sesuai', 'kosong'].map(function (q) { return h('span', {}, h('span', { class: 'st sm ' + BK_KUADRAN[q][1], text: BK_KUADRAN[q][0] }), ' ' + BK_KUADRAN[q][2] + ' (' + cnt(q) + ')'); }))]);
    var t = h('table', { class: 'tbl bk-tbl' });
    append(t, h('thead', {}, h('tr', {}, ['Jabatan', 'Kelas', 'Formasi (K)', 'Eksisting peta (B)', 'Selisih peta', 'Efektif di tim', 'Alokasi ideal ABK', 'Selisih ABK', 'Kesimpulan'].map(function (c, i) { return h('th', { class: (i && i < 8 ? 'num ' : '') + (i ? 'nw' : ''), text: c }); }))));
    var tb = h('tbody'), last = '', sg = function (v, d) { if (v == null) return '—'; if (Math.abs(v) < 0.05) v = 0; return (v > 0 ? '+' : '') + fmt(v, d || 0); };
    J.list.forEach(function (j) {
      if (j.jenis !== last) { tb.appendChild(h('tr', { class: 'grp-row' }, h('td', { colspan: 9 }, h('b', { text: 'Jabatan ' + j.jenis }))));  last = j.jenis; }
      var q = BK_KUADRAN[j.kuadran];
      tb.appendChild(h('tr', { title: Object.keys(j.units).map(function (u) { return u + ': ' + j.units[u]; }).join('\n') }, h('td', { class: 'bk-unit' }, h('b', { text: j.nama }), h('div', { class: 'unit-split', text: Object.keys(j.units).map(function (u) { return u + ' (' + j.units[u] + ')'; }).join(', ') || '—' })),
        h('td', { class: 'num', text: j.kelas || '—' }), h('td', { class: 'num', text: j.k == null ? '—' : fmt(j.k) }), h('td', { class: 'num', text: j.b == null ? '—' : fmt(j.b) }), h('td', { class: 'num', text: sg(j.selPeta) }),
        h('td', { class: 'num', text: fmt(j.ef) }), h('td', { class: 'num', text: j.alok ? fmt(j.alok, 1) : '—' }), h('td', { class: 'num', text: j.alok ? sg(j.selAbk, 1) : '—' }),
        h('td', { class: 'nw' }, h('span', { class: 'st sm ' + q[1], title: q[2], text: q[0] }))));
    });
    t.appendChild(tb);
    append(box, [h('div', { class: 'tbl-wrap' }, t), h('p', { class: 'hint', text: 'Eksisting peta (B) dihitung dari seluruh ASN Direktorat pada data nominatif; "efektif di tim" hanya anggota tim kerja yang tidak tugas belajar meninggalkan tugas/BKO. Alokasi ideal memakai jam kerja ABK (estimasi awal) sehingga perlu divalidasi bersama PJ.' })]);
  }
  function bkJenisAgg(A) {
    var G = ['Struktural', 'Fungsional', 'Pelaksana', 'Alih daya'], R = {};
    G.forEach(function (g) { R[g] = { jenis: g, n: 0, ef: 0, alok: 0, k: 0, b: 0, jab: 0 }; });
    A.jab.list.forEach(function (j) { var r = R[j.jenis] || (R[j.jenis] = { jenis: j.jenis, n: 0, ef: 0, alok: 0, k: 0, b: 0, jab: 0 }); r.n += j.n; r.ef += j.ef; r.alok += j.alok; if (j.k != null) { r.k += j.k; r.b += j.b || 0; } if (j.n) r.jab++; });
    return G.map(function (g) { return R[g]; });
  }
  function renderBkJenis(A) {
    var box = clear($('bkJenisBody')), agg = bkJenisAgg(A), tot = agg.reduce(function (a, r) { return a + r.n; }, 0);
    append(box, [h('div', { class: 'card-h' }, h('div', {}, h('h3', { style: 'margin:0', text: 'Analisis per jenis jabatan' }), h('div', { class: 'hint', text: 'Jenis jabatan mengikuti peta jabatan (Struktural: Direktur, Kepala Subdirektorat, Kepala Subbagian; Fungsional; Pelaksana); tenaga alih daya ditampilkan terpisah. Direktur dihitung dari data pimpinan karena tidak tercantum di tim kerja. Alokasi ideal ABK dibagi ke jabatan sesuai porsinya di tiap unit.' }))),
      h('div', { class: 'kpis kpis-sm' }, agg.map(function (r) { return h('div', { class: 'kpi' }, h('div', { class: 'k-label', text: r.jenis }), h('div', { class: 'k-val', text: fmt(r.n) }), h('div', { class: 'k-sub', text: pctTxt(pct(r.n, tot)) + ' · ' + r.jab + ' jabatan' + (r.jenis !== 'Alih daya' ? ' · formasi ' + fmt(r.k) : '') })); }))]);
    // ringkasan
    var t1 = h('table', { class: 'tbl bk-tbl' });
    append(t1, [h('thead', {}, h('tr', {}, ['Jenis jabatan', 'Pegawai', 'Efektif', 'Porsi', 'Formasi peta (K)', 'Eksisting peta (B)', 'Selisih peta', 'Alokasi ideal ABK', 'Selisih ABK'].map(function (c, i) { return h('th', { class: i ? 'num nw' : '', text: c }); }))),
      h('tbody', {}, agg.map(function (r) { var ad = r.jenis === 'Alih daya'; return h('tr', {}, h('td', {}, h('b', { text: r.jenis })), h('td', { class: 'num', text: fmt(r.n) }), h('td', { class: 'num', text: fmt(r.ef) }), h('td', { class: 'num', text: pctTxt(pct(r.n, tot)) }),
        h('td', { class: 'num', text: ad ? '—' : fmt(r.k) }), h('td', { class: 'num', text: ad ? '—' : fmt(r.b) }), h('td', { class: 'num', text: ad ? '—' : (r.b - r.k > 0 ? '+' : '') + fmt(r.b - r.k) }),
        h('td', { class: 'num', text: r.alok ? fmt(r.alok, 1) : '—' }), h('td', { class: 'num', text: r.alok ? (r.ef - r.alok > 0.05 ? '+' : '') + fmt(Math.abs(r.ef - r.alok) < 0.05 ? 0 : r.ef - r.alok, 1) : '—' })); }))]);
    // komposisi per unit
    var units = A.subs.map(function (u) { return { nama: u.nama, tim: u.tim, rows: u.rows, jam: u.jam }; }).concat((A.tuF ? A.tuF.F : []).map(function (f) { return { nama: f.nama, tim: 'Subbagian Tata Usaha', rows: f.rows, jam: f.jam }; }));
    var J = {}; A.jab.list.forEach(function (j) { J[j.key] = j; });
    var jenisOf = function (r) { if (r.status === 'Alih Daya') return 'Alih daya'; var hit = A.jab.list.filter(function (j) { return j.jenis !== 'Alih daya' && j.units && j.nama && bkJabKey(j.nama) === bkJabKey(r.jabatan); })[0]; return hit ? hit.jenis : (BK_JF_RE.test(r.jabatan) ? 'Fungsional' : 'Pelaksana'); };
    var t2 = h('table', { class: 'tbl bk-tbl' });
    append(t2, h('thead', {}, h('tr', {}, ['Unit', 'Fungsional', 'Pelaksana', 'Alih daya', 'Rasio JF : pelaksana', 'Σ jam/tahun', 'Jam per pegawai efektif', 'Catatan'].map(function (c, i) { return h('th', { class: (i && i < 7 ? 'num ' : '') + (i ? 'nw' : ''), text: c }); }))));
    var tb2 = h('tbody'), jpe = [];
    units.forEach(function (u) { var ef = u.rows.filter(bkEfektif).length; u.jpp = ef ? u.jam / ef : 0; if (u.jam) jpe.push(u.jpp); });
    var avgJ = jpe.length ? jpe.reduce(function (a, v) { return a + v; }, 0) / jpe.length : 0;
    units.forEach(function (u) {
      var c = { Fungsional: 0, Pelaksana: 0, 'Alih daya': 0, Struktural: 0 }; u.rows.forEach(function (r) { var g = jenisOf(r); c[g] = (c[g] || 0) + 1; });
      var note = !c.Fungsional && u.tim !== 'Subbagian Tata Usaha' ? 'Tanpa JF — substansi ditangani pelaksana' : c['Alih daya'] > (c.Fungsional + c.Pelaksana) ? 'Didominasi alih daya' : u.jam && u.jpp > avgJ * 1.3 ? 'Jam per pegawai tinggi' : u.jam && u.jpp < avgJ * 0.7 ? 'Jam per pegawai rendah' : '';
      tb2.appendChild(h('tr', {}, h('td', { class: 'bk-unit' }, h('b', { text: u.nama }), h('div', { class: 'unit-split', text: u.tim })), h('td', { class: 'num', text: c.Fungsional }), h('td', { class: 'num', text: c.Pelaksana }), h('td', { class: 'num', text: c['Alih daya'] }),
        h('td', { class: 'num nw', text: c.Pelaksana ? fmt(c.Fungsional / c.Pelaksana, 2) + ' : 1' : c.Fungsional ? 'semua JF' : '—' }), h('td', { class: 'num', text: u.jam ? fmt(u.jam) : '—' }), h('td', { class: 'num', text: u.jam ? fmt(u.jpp) : '—' }), h('td', { class: 'hint', text: note })));
    });
    t2.appendChild(tb2);
    // daftar jabatan per jenis
    var t3 = h('table', { class: 'tbl bk-tbl' }), tb3 = h('tbody'), last = '';
    append(t3, h('thead', {}, h('tr', {}, ['Jabatan', 'Kelas', 'Pegawai', 'Sebaran unit', 'Formasi (K)', 'Eksisting (B)', 'Alokasi ideal ABK'].map(function (c, i) { return h('th', { class: (i === 1 || i === 2 || i > 3 ? 'num ' : '') + (i ? 'nw' : ''), text: c }); }))));
    A.jab.list.filter(function (j) { return j.n; }).forEach(function (j) {
      if (j.jenis !== last) { var a = agg.filter(function (r) { return r.jenis === j.jenis; })[0]; tb3.appendChild(h('tr', { class: 'grp-row' }, h('td', { colspan: 7 }, h('b', { text: 'Jabatan ' + j.jenis + ' — ' + (a ? a.n : '') + ' pegawai' })))); last = j.jenis; }
      tb3.appendChild(h('tr', {}, h('td', { class: 'bk-unit', text: j.nama }), h('td', { class: 'num', text: j.kelas || '—' }), h('td', { class: 'num', text: j.n }), h('td', { class: 'hint wraptxt', text: Object.keys(j.units).map(function (u) { return u + ' (' + j.units[u] + ')'; }).join(', ') }),
        h('td', { class: 'num', text: j.k == null ? '—' : fmt(j.k) }), h('td', { class: 'num', text: j.b == null ? '—' : fmt(j.b) }), h('td', { class: 'num', text: j.alok ? fmt(j.alok, 1) : '—' })));
    });
    t3.appendChild(tb3);
    append(box, [h('h4', { text: 'Ringkasan per jenis jabatan' }), h('div', { class: 'tbl-wrap' }, t1), h('h4', { text: 'Komposisi jenis jabatan per unit' }), h('div', { class: 'tbl-wrap' }, t2),
      h('h4', { text: 'Daftar jabatan per jenis' }), h('div', { class: 'tbl-wrap' }, t3)]);
  }
  /** Resume: rumusan hasil analisis dalam bentuk butir. */
  /* ===== REKOMENDASI PENATAAN TIM KERJA =====
     Disusun dari ABK (proporsi ideal) dan susunan tim kerja. Ambang rentang kendali dapat disesuaikan di BKP. */
  var BKP = { pecahPj: 10, spanPj: 8, timMax: 25, pjPerKetua: 4, spanKasubbag: 10, fungsiMin: 3, gabungMax: 3 };
  var BKP_NAMA = [[/wirausaha/i, 'Kewirausahaan Mahasiswa'], [/kreativitas|minat,? (dan )?bakat/i, 'Kreativitas, Minat, dan Bakat Mahasiswa', 'talenta'],
    [/seni|budaya|olahraga/i, 'Prestasi Seni, Budaya, dan Olahraga', 'talenta'], [/sains|riset/i, 'Prestasi Sains dan Riset', 'talenta'],
    [/administrasi akademik|ijazah|legalisir/i, 'Layanan Administrasi Akademik'], [/ratifikasi|konvensi|kerangka kualifikasi/i, 'Kerangka Kualifikasi dan Rekognisi Internasional'],
    [/tracer|penelusuran lulusan/i, 'Penelusuran Lulusan'], [/uji kompetensi/i, 'Uji Kompetensi'], [/kedokteran|kesehatan/i, 'Standar Pendidikan Kedokteran dan Kesehatan'],
    [/spmi|sistem penjaminan mutu/i, 'Sistem Penjaminan Mutu Internal'], [/\brpl\b|rekognisi pembelajaran/i, 'Rekognisi Pembelajaran Lampau'], [/internasional/i, 'Pembelajaran Internasional'],
    [/disabilitas|inklusif/i, 'Pendidikan Inklusif'], [/kekerasan|ppkpt|satgas/i, 'Pencegahan dan Penanganan Kekerasan'], [/kurikulum/i, 'Kurikulum'], [/digital/i, 'Teknologi Pembelajaran Digital'],
    [/organisasi|pemberdayaan masyarakat/i, 'Organisasi dan Pengabdian Mahasiswa']];
  function bkpSum(a, f) { return a.reduce(function (s, x) { return s + (f ? f(x) : x); }, 0); }
  function bkpTema(it) { var t = [it.program, it.ro, it.kegiatan].join(' '); return BKP_NAMA.filter(function (p) { return p[0].test(t); })[0] || null; }
  function bkpKunci(it) { if (it._nama) return it._nama; var hit = bkpTema(it); return hit ? hit[1] : String(it.program || it.ro || it.kode_ro || '').slice(0, 60); }
  function bkpKata(s) { return bkNorm(s).split(' ').filter(function (w) { return w.length > 3 && w !== 'mahasiswa'; }); }
  var BKP_INTL = /luar negeri|internasional|asing|konversi/i;
  /** RO layanan dengan banyak jenis layanan dirinci per komponen (mis. "... meliputi A, B, C, serta D"). */
  function bkpKomponen(it) {
    var t = String(it.kegiatan || ''), i = t.search(/meliputi|terdiri atas|antara lain/i); if (i < 0) return null;
    var parts = t.slice(i).replace(/^(meliputi|terdiri atas|antara lain)\s*:?\s*/i, '').replace(/\.$/, '').split(/,\s*(?:serta\s+|dan\s+)?|\s+serta\s+/).map(function (x) { return x.trim(); }).filter(Boolean);
    if (parts.length < 3) return null;
    var label = function (x) { var m = x.match(/\(([A-Z]{2,8})\)/); return m ? m[1] : x.replace(/^layanan\s+/i, '').split(' ').slice(0, 3).join(' '); };
    var intl = parts.filter(function (x) { return BKP_INTL.test(x); }), dom = parts.filter(function (x) { return !BKP_INTL.test(x); });
    if (!intl.length || !dom.length) return null;
    var j = bkNum(it.jam_kerja);
    return [{ kode_ro: it.kode_ro + ' (' + dom.map(label).join(', ') + ')', jam_kerja: j * dom.length / parts.length, _nama: bkpKunci(it), _intl: false },
      { kode_ro: it.kode_ro + ' (' + intl.map(label).join(', ') + ')', jam_kerja: j * intl.length / parts.length, _nama: 'Penyetaraan dan Rekognisi Internasional', _intl: true }];
  }
  /** Bagi kegiatan satu PJ menjadi dua kelompok tematik dengan jam seimbang. */
  function bkpBelah(items) {
    var tot = bkpSum(items, function (it) { return bkNum(it.jam_kerja); }) || 1, dom = items.slice().sort(function (a, b) { return bkNum(b.jam_kerja) - bkNum(a.jam_kerja); })[0];
    if (dom && bkNum(dom.jam_kerja) / tot > 0.7) { var kp = bkpKomponen(dom); if (kp) items = items.filter(function (it) { return it !== dom; }).concat(kp); }
    var kl = {}, ord = [];
    items.forEach(function (it) {
      var tm = bkpTema(it), k = it._intl ? 'intl' : (tm && tm[2]) || (BKP_INTL.test([it.program, it.ro].join(' ')) && items.some(function (x) { return x._intl; }) ? 'intl' : bkpKunci(it));
      if (!kl[k]) { kl[k] = { nama: [], items: [], jam: 0 }; ord.push(kl[k]); }
      var nm = bkpKunci(it); if (kl[k].nama.indexOf(nm) < 0) kl[k].nama.push(nm); kl[k].items.push(it); kl[k].jam += bkNum(it.jam_kerja);
    });
    ord.sort(function (a, b) { return b.jam - a.jam; });
    var G = [{ items: [], jam: 0, nama: [] }, { items: [], jam: 0, nama: [] }];
    ord.forEach(function (c) { var g = G[0].jam <= G[1].jam ? G[0] : G[1]; g.items = g.items.concat(c.items); g.jam += c.jam; g.nama = g.nama.concat(c.nama.filter(function (n) { return g.nama.indexOf(n) < 0; })); });
    G.forEach(function (g) { var n = g.nama.filter(function (x) { return x !== 'Penyetaraan dan Rekognisi Internasional' || g.nama.length === 1; }); if (n.length < g.nama.length && !/internasional/i.test(n.join(' '))) n.unshift('Penyetaraan Internasional');
      g.list = n; g.nama = n.length > 1 ? n.slice(0, -1).join(', ') + ' serta ' + n[n.length - 1] : (n[0] || ''); });
    return G;
  }
  function bkpLevel(j) { j = j || ''; return /ahli utama/i.test(j) ? 5 : /ahli madya/i.test(j) ? 4 : /ahli muda/i.test(j) ? 3 : /ahli pertama|penyelia/i.test(j) ? 2 : /mahir|terampil/i.test(j) ? 1.5 : 1; }
  function bkpGol(g) {
    var m = String(g || '').match(/^(IV|III|II|I)\/([a-e])/i); if (m) return ({ I: 1, II: 2, III: 3, IV: 4 })[m[1].toUpperCase()] * 10 + 'abcde'.indexOf(m[2].toLowerCase());
    var R = { I: 1, II: 2, III: 3, IV: 4, V: 5, VI: 6, VII: 7, VIII: 8, IX: 9, X: 10, XI: 11, XII: 12, XIII: 13 }, p = R[String(g || '').toUpperCase()];
    return p ? 20 + p : 0; // golongan PPPK
  }
  /** Kandidat indikatif: ASN efektif yang belum memimpin, diurutkan menurut jenjang jabatan, kelas, golongan. */
  function bkpKandidat(rows, termasukPj) {
    return rows.filter(function (r) { return r.status !== 'Alih Daya' && bkEfektif(r) && (r.peran === 'Anggota' || (termasukPj && r.peran === 'Penanggung Jawab')); })
      .sort(function (a, b) { return bkpLevel(b.jabatan) - bkpLevel(a.jabatan) || (Number(b.kelas) || 0) - (Number(a.kelas) || 0) || bkpGol(b.gol) - bkpGol(a.gol); }).slice(0, 3);
  }
  function bkpBulat(list, valFn, total) {
    var base = list.map(function (u) { var v = Math.max(0, valFn(u)); return { u: u, f: Math.floor(v), r: v - Math.floor(v) }; });
    var sisa = total - bkpSum(base, function (b) { return b.f; });
    base.slice().sort(function (a, b) { return b.r - a.r; }).forEach(function (b, i) { if (i < sisa) b.f++; });
    base.forEach(function (b) { b.u._target = b.f; });
  }
  function bkpBisaDialihkan(r) { return bkEfektif(r) && r.peran === 'Anggota' && !BK_JF_RE.test(r.jabatan || ''); }
  function bkpJabSaran(rows) {
    var c = {}; rows.filter(bkpBisaDialihkan).forEach(function (r) { var j = r.status === 'Alih Daya' ? 'Tenaga alih daya' : (r.jabatan || '—'); c[j] = (c[j] || 0) + 1; });
    return Object.keys(c).sort(function (a, b) { return c[b] - c[a]; }).slice(0, 2).map(function (k) { return k + ' (' + c[k] + ')'; }).join(', ');
  }
  /** Pemerataan bilangan bulat: penerima terbesar dulu, donor dari tim yang sama diutamakan; hanya pelaksana/alih daya yang dialihkan. */
  function bkpMutasi(units) {
    var don = units.filter(function (u) { return u.ef > u._target; }).map(function (u) { return { u: u, give: Math.min(u.ef - u._target, u.rows.filter(bkpBisaDialihkan).length) }; });
    var rec = units.filter(function (u) { return u._target > u.ef; }).map(function (u) { return { u: u, need: u._target - u.ef }; }).sort(function (a, b) { return b.need - a.need; });
    var out = [];
    rec.forEach(function (r) {
      while (r.need > 0) {
        var pool = don.filter(function (d) { return d.give > 0; }); if (!pool.length) break;
        pool.sort(function (a, b) { return b.give - a.give; });
        var d = pool.filter(function (x) { return x.u.tim === r.u.tim; })[0] || pool[0], n = Math.min(d.give, r.need);
        d.give -= n; r.need -= n;
        var ex = out.filter(function (o) { return o.dari === d.u && o.ke === r.u; })[0]; if (ex) ex.n += n; else out.push({ dari: d.u, ke: r.u, n: n });
      }
      r.u._kurang = r.need;
    });
    out.forEach(function (o) { o.jab = bkpJabSaran(o.dari.rows); });
    return out;
  }
  function bkPenataan(A) {
    var P = { mutasi: [], pjBaru: [], gabung: [], ketua: [], tims: [], tu: null, usulan: [] };
    var T = S.bkTim || { rows: [] }, subs = A.subs.filter(function (u) { return u.ef > 0; });
    if (!subs.some(function (u) { return u.jam; })) { P.kosong = true; return P; }
    bkpBulat(subs, function (u) { return u.jam ? u.alokasi : u.ef; }, bkpSum(subs, function (u) { return u.ef; }));
    P.mutasi = bkpMutasi(subs);
    // 1) PJ dengan alokasi/anggota besar dan lebih dari satu tema kegiatan dipecah
    subs.forEach(function (u) {
      var besar = Math.max(u.ef, u._target); if (besar < BKP.pecahPj || u.items.length < 2) return;
      var G = bkpBelah(u.items); if (!G[1].items.length) return;
      var kw = bkpKata(u.nama), sk = G.map(function (g) { var w = bkpKata(g.nama); return w.filter(function (x) { return kw.indexOf(x) >= 0; }).length; });
      var iLama = sk[0] === sk[1] ? (G[0].jam >= G[1].jam ? 0 : 1) : (sk[0] > sk[1] ? 0 : 1), lama = G[iLama], baru = G[1 - iLama], tot = (lama.jam + baru.jam) || 1;
      var nBaru = Math.max(2, Math.round(u._target * baru.jam / tot)), nLama = Math.max(2, u._target - nBaru);
      P.pjBaru.push({ u: u, lama: { nama: lama.nama, list: lama.list, items: lama.items, jam: lama.jam, n: nLama }, baru: { nama: baru.nama, list: baru.list, items: baru.items, jam: baru.jam, n: nBaru }, kandidat: bkpKandidat(u.rows) });
    });
    var dipecah = function (u) { return P.pjBaru.filter(function (p) { return p.u === u; })[0]; };
    // 2) PJ kecil berbeban rendah dalam satu tim dapat digabung
    var timList = []; subs.forEach(function (u) { if (timList.indexOf(u.tim) < 0) timList.push(u.tim); });
    timList.forEach(function (t) {
      var kecil = subs.filter(function (u) { return u.tim === t && !dipecah(u) && u.status === 'Rendah'; }).sort(function (a, b) { return a._target - b._target; });
      if (kecil.length >= 2 && kecil[0]._target <= BKP.gabungMax && kecil[0]._target + kecil[1]._target <= BKP.spanPj)
        P.gabung.push({ tim: t, units: [kecil[0], kecil[1]], n: kecil[0]._target + kecil[1]._target });
    });
    var digabung = function (u) { return P.gabung.filter(function (g) { return g.units.indexOf(u) >= 0; })[0]; };
    // 3) tim kerja: rentang kendali ketua, jabatan ketua lowong, tim kerja baru
    timList.forEach(function (t) {
      var us = subs.filter(function (u) { return u.tim === t; }), rowsT = T.rows.filter(function (r) { return r.tim === t; });
      var kepala = rowsT.filter(function (r) { return !r.sub; }), low = (T.lowong || []).filter(function (r) { return r.tim === t && !r.sub; });
      var nPj = us.length + P.pjBaru.filter(function (p) { return p.u.tim === t; }).length - P.gabung.filter(function (g) { return g.tim === t; }).length;
      var target = bkpSum(us, function (u) { return u._target; }) + kepala.length;
      var o = { nama: t, n: rowsT.length, ef: bkpSum(us, function (u) { return u.ef; }) + kepala.filter(bkEfektif).length, target: target, nPjNow: us.length, nPj: nPj,
        jam: bkpSum(us, function (u) { return u.jam; }), kepala: kepala, low: low, catatan: [] };
      o.pJam = A.subTotJ ? o.jam / A.subTotJ : 0; o.pEf = A.subTotE ? bkpSum(us, function (u) { return u.ef; }) / A.subTotE : 0;
      P.tims.push(o);
      low.forEach(function (l) {
        var struk = kepala.filter(function (r) { return /^Kepala/.test(r.peran); })[0];
        P.ketua.push({ jenis: 'isi', tim: t, jabatan: l.peran + ' ' + t.replace(/^Tim Kerja /, ''), kandidat: bkpKandidat(rowsT, true),
          alasan: 'Jabatan masih lowong.' + (struk ? ' ' + struk.peran + ' berperan pada tingkat strategis dan pembinaan; ketua tim mengoordinasikan ' + nPj + ' PJ secara operasional.' : '') });
        o.catatan.push(l.peran + ' lowong');
      });
      if (target > BKP.timMax || nPj > BKP.pjPerKetua) {
        var sp = P.pjBaru.filter(function (p) { return p.u.tim === t; }).sort(function (a, b) { return b.u._target - a.u._target; })[0];
        var pindah = sp ? [sp.u] : us.slice().sort(function (a, b) { return b._target - a._target; }).slice(0, Math.ceil(us.length / 2));
        var nB = bkpSum(pindah, function (u) { return u._target; }) + 1;
        var nmB = sp ? 'Tim Kerja ' + sp.u.nama.replace(/ dan /, ', ').replace(/,([^,]*)$/, ', dan$1').replace(/, dan dan/, ', dan') : 'Tim Kerja ' + t.replace(/^Tim Kerja /, '') + ' II';
        P.ketua.push({ jenis: 'baru', tim: t, timBaru: nmB, pindah: pindah, n: nB, sisa: target - nB + 1, kandidat: bkpKandidat([].concat.apply([], pindah.map(function (u) { return u.rows; })), true),
          alasan: 'Bila alokasi ideal dipenuhi, ' + t + ' menjadi ±' + target + ' pegawai dengan ' + nPj + ' PJ (batas rentang kendali: ' + BKP.timMax + ' pegawai / ' + BKP.pjPerKetua + ' PJ per ketua).' });
        o.catatan.push('melampaui rentang kendali ketua');
        pindah.forEach(function (u) { u._timBaru = nmB; });
      }
    });
    // 4) Subbagian Tata Usaha: koordinator/PJ fungsi
    if (A.tuF && A.tuF.F.length) {
      var F = A.tuF.F.filter(function (f) { return f.n > 0; }).map(function (f) { return { nama: f.nama, tim: BK_TU, ef: f.ef, n: f.n, rows: f.rows, alokasi: f.alokasi, jam: f.jam }; });
      bkpBulat(F, function (f) { return f.jam ? f.alokasi : f.ef; }, bkpSum(F, function (f) { return f.ef; }));
      var tuRows = T.rows.filter(function (r) { return r.tim === BK_TU; }), kas = tuRows.filter(function (r) { return !r.sub; });
      var adaPj = tuRows.some(function (r) { return r.peran === 'Penanggung Jawab'; }), direct = adaPj ? 0 : tuRows.length - kas.length;
      var U = { mutasi: bkpMutasi(F), F: F, direct: direct, adaPj: adaPj, pj: [] };
      if (direct > BKP.spanKasubbag) {
        var grp = F.map(function (f) { return { nama: [f.nama], f: [f], n: f._target }; });
        grp.sort(function (a, b) { return a.n - b.n; });
        for (var i = 0; i < grp.length; i++) {
          var g = grp[i]; if (!g || g.n >= BKP.fungsiMin) continue;
          var mitra = grp.filter(function (x) { return x && x !== g && x.n + g.n <= BKP.spanPj; }).sort(function (a, b) { return a.n - b.n; })[0];
          if (mitra) { mitra.nama = g.nama.concat(mitra.nama); mitra.f = g.f.concat(mitra.f); mitra.n += g.n; grp[i] = null; }
        }
        grp.filter(Boolean).forEach(function (g) {
          var nama = g.nama.length > 1 ? g.nama.slice(0, -1).join(', ') + ' serta ' + g.nama[g.nama.length - 1] : g.nama[0];
          var bagi = g.n >= BKP.pecahPj && / dan /.test(nama) && g.nama.length === 1 ? nama.split(' dan ') : null;
          U.pj.push({ nama: nama, n: g.n, gabung: g.nama.length > 1, bagi: bagi, kandidat: bkpKandidat([].concat.apply([], g.f.map(function (f) { return f.rows; }))) });
        });
      }
      P.tu = U;
    }
    // 5) susunan usulan
    subs.forEach(function (u) {
      var tim = u._timBaru || u.tim, sp = dipecah(u), gb = digabung(u);
      if (sp) {
        P.usulan.push({ tim: tim, unit: 'PJ ' + sp.lama.nama, status: 'Lingkup disesuaikan (PJ saat ini)', now: u.ef, target: sp.lama.n });
        P.usulan.push({ tim: tim, unit: 'PJ ' + sp.baru.nama, status: 'PJ baru', now: 0, target: sp.baru.n, baru: true });
      } else if (gb) {
        if (gb.units[0] === u) P.usulan.push({ tim: tim, unit: 'PJ ' + gb.units.map(function (x) { return x.nama; }).join(' dan '), status: 'Penggabungan 2 PJ', now: bkpSum(gb.units, function (x) { return x.ef; }), target: gb.n });
      } else P.usulan.push({ tim: tim, unit: 'PJ ' + u.nama, status: u._target > u.ef ? 'Diperkuat' : u._target < u.ef ? 'Sumber pemerataan' : 'Tetap', now: u.ef, target: u._target });
    });
    if (P.tu) P.tu.F.forEach(function (f) { P.usulan.push({ tim: BK_TU, unit: 'Fungsi ' + f.nama, status: f._target > f.ef ? 'Diperkuat' : f._target < f.ef ? 'Sumber pemerataan' : 'Tetap', now: f.ef, target: f._target }); });
    var ordT = []; P.usulan.forEach(function (r) { if (ordT.indexOf(r.tim) < 0) ordT.push(r.tim); });
    P.usulan.sort(function (a, b) { return ordT.indexOf(a.tim) - ordT.indexOf(b.tim); });
    return P;
  }
  function bkpKandTxt(k) { if (S.user && S.user.role === 'PIMPINAN') return 'nama tidak ditampilkan untuk peran Pimpinan'; return k.length ? k.map(function (r) { return r.nama + ' (' + [r.jabatan, r.gol].filter(Boolean).join(' · ') + ')'; }).join('; ') : 'belum ada ASN yang memenuhi — pertimbangkan penugasan dari unit lain'; }
  function bkpRoTxt(items) { return items.map(function (it) { return it.kode_ro; }).filter(function (v, i, a) { return a.indexOf(v) === i; }).join(', '); }
  /** Isi rekomendasi sebagai elemen; dipakai di layar dan cetak. */
  function bkpIsi(A, P, cetak) {
    var out = [], sec = function (t, kids) { out.push(h('h4', { class: 'bkp-h', text: t })); out = out.concat(kids); };
    var li = function (b, txt, sub) { return h('li', {}, b ? h('b', { text: b }) : null, txt ? ' ' + txt : '', sub || null); };
    var nb = P.ketua.filter(function (k) { return k.jenis === 'baru'; }), ni = P.ketua.filter(function (k) { return k.jenis === 'isi'; });
    var nMut = bkpSum(P.mutasi, function (m) { return m.n; }) + (P.tu ? bkpSum(P.tu.mutasi, function (m) { return m.n; }) : 0);
    out.push(h('div', { class: 'bkp-kpis' }, [['PJ baru', P.pjBaru.length + (P.tu ? P.tu.pj.length : 0), P.pjBaru.length + ' substansi' + (P.tu && P.tu.pj.length ? ' · ' + P.tu.pj.length + ' fungsi TU' : '')],
      ['Ketua tim kerja', nb.length + ni.length, (nb.length ? nb.length + ' tim baru' : '') + (nb.length && ni.length ? ' · ' : '') + (ni.length ? ni.length + ' jabatan lowong' : '') || 'tidak ada perubahan'],
      ['Penggabungan PJ', P.gabung.length, P.gabung.length ? 'PJ kecil berbeban rendah' : 'tidak ada'], ['Pemerataan pegawai', nMut, 'pegawai pelaksana/alih daya']].map(function (k) {
      return h('div', { class: 'kpi' }, h('div', { class: 'k-label', text: k[0] }), h('div', { class: 'k-val', text: fmt(k[1]) }), h('div', { class: 'k-sub', text: k[2] }));
    })));
    // kondisi per tim
    sec('1. Kondisi tim kerja saat ini', [h('div', { class: 'tbl-wrap' }, h('table', { class: 'tbl bk-tbl' }, h('thead', {}, h('tr', {}, ['Tim kerja', 'Pegawai (efektif)', 'PJ', 'Porsi beban ABK', 'Porsi pegawai', 'Pegawai ideal*', 'Pimpinan tim', 'Catatan'].map(function (x) { return h('th', { text: x }); }))),
      h('tbody', {}, P.tims.map(function (t) {
        return h('tr', {}, h('td', { text: t.nama }), h('td', { class: 'num', text: t.n + ' (' + t.ef + ')' }), h('td', { class: 'num', text: t.nPjNow }), h('td', { class: 'num', text: pctTxt(t.pJam * 100) }), h('td', { class: 'num', text: pctTxt(t.pEf * 100) }),
          h('td', { class: 'num', text: '±' + t.target }), h('td', { text: t.kepala.map(function (r) { return r.peran; }).concat(t.low.map(function (r) { return r.peran + ' (lowong)'; })).join(', ') || '—' }),
          h('td', { text: t.catatan.join('; ') || (t.target < t.ef ? 'sumber pemerataan' : t.target > t.ef ? 'perlu penguatan' : 'seimbang') }));
      }).concat(P.tu ? [h('tr', {}, h('td', { text: BK_TU }), h('td', { class: 'num', text: String(bkpSum(P.tu.F, function (f) { return f.n; }) + 1) }), h('td', { class: 'num', text: P.tu.adaPj ? '' : '0' }), h('td', { colspan: 3, class: 'muted', text: 'dinilai terpisah (dukungan manajemen)' }),
        h('td', { text: 'Kepala Subbagian' }), h('td', { text: P.tu.direct > BKP.spanKasubbag ? P.tu.direct + ' pegawai melapor langsung ke Kepala Subbagian' : '' }))] : [])))),
      h('div', { class: 'hint', text: '* Pegawai ideal = proporsi beban ABK × jumlah pegawai efektif PJ substansi saat ini, ditambah pimpinan tim; jumlah total tetap, hanya penyebarannya yang berubah.' })]);
    // PJ baru
    var pjL = P.pjBaru.map(function (p) {
      return li('Pecah PJ ' + p.u.nama + ' (' + p.u.tim.replace(/^Tim Kerja /, '') + ').', 'Saat ini ' + p.u.ef + ' pegawai efektif menangani ' + p.u.nRO + ' RO / ' + p.u.nKeg + ' kegiatan (' + fmt(p.u.jam) + ' jam ABK, ' + pctTxt(p.u.pIdeal * 100) + ' beban PJ substansi); alokasi ideal ±' + p.u._target + ' pegawai, melampaui rentang kendali satu PJ (±' + BKP.spanPj + ').',
        h('ul', {}, h('li', {}, h('b', { text: 'PJ ' + p.lama.nama }), ' — dipimpin PJ saat ini; RO ' + bkpRoTxt(p.lama.items) + ' (' + fmt(p.lama.jam) + ' jam) · ±' + p.lama.n + ' pegawai.'),
          h('li', {}, h('b', { text: 'PJ baru: ' + p.baru.nama }), ' — RO ' + bkpRoTxt(p.baru.items) + ' (' + fmt(p.baru.jam) + ' jam) · ±' + p.baru.n + ' pegawai.'),
          [p.lama, p.baru].filter(function (g) { return g.n > BKP.spanPj && g.list && g.list.length > 1; }).map(function (g) { return h('li', { text: 'PJ ' + g.nama + ' masih ±' + g.n + ' pegawai; bila beban terkonfirmasi, dapat dibagi lagi menjadi PJ ' + g.list.join(' dan PJ ') + '.' }); }),
          h('li', { class: 'muted', text: 'Kandidat PJ baru (indikatif): ' + bkpKandTxt(p.kandidat) + '.' })));
    });
    if (P.tu) P.tu.pj.forEach(function (g) {
      pjL.push(li('PJ Fungsi ' + g.nama + ' (Subbagian Tata Usaha).', '±' + g.n + ' pegawai' + (g.gabung ? '; fungsi kecil digabung agar rentang kendali memadai' : '') + (g.bagi ? '; bila beban tetap tinggi dapat dibagi menjadi ' + g.bagi.join(' dan ') : '') + '.',
        h('ul', {}, h('li', { class: 'muted', text: 'Kandidat (indikatif): ' + bkpKandTxt(g.kandidat) + '.' }))));
    });
    if (P.tu && P.tu.pj.length) pjL.unshift(li('Subbagian Tata Usaha belum memiliki PJ fungsi:', P.tu.direct + ' pegawai melapor langsung ke Kepala Subbagian (batas wajar ±' + BKP.spanKasubbag + '). Usulkan ' + P.tu.pj.length + ' PJ fungsi berikut.'));
    sec('2. Usulan jabatan penanggung jawab (PJ) baru', [pjL.length ? h('ol', { class: 'bkp-list' }, pjL) : h('p', { class: 'muted', text: 'Tidak ada PJ yang melampaui rentang kendali.' })]);
    // ketua
    var kL = P.ketua.map(function (k) {
      if (k.jenis === 'isi') return li('Isi jabatan ' + k.jabatan + '.', k.alasan, h('ul', {}, h('li', { class: 'muted', text: 'Kandidat (indikatif): ' + bkpKandTxt(k.kandidat) + '.' })));
      return li('Bentuk ' + k.timBaru + ' dengan Ketua Tim Kerja baru.', k.alasan, h('ul', {}, h('li', { text: 'Dipindahkan ke tim baru: ' + k.pindah.map(function (u) { var sp = P.pjBaru.filter(function (p) { return p.u === u; })[0]; return sp ? 'PJ ' + sp.lama.nama + ' dan PJ ' + sp.baru.nama : 'PJ ' + u.nama; }).join('; ') + ' (±' + k.n + ' pegawai termasuk ketua).' }),
        h('li', { text: k.tim + ' tetap dengan PJ lainnya (±' + k.sisa + ' pegawai termasuk ketua).' }), h('li', { class: 'muted', text: 'Kandidat ketua (indikatif): ' + bkpKandTxt(k.kandidat) + '.' })));
    });
    sec('3. Usulan ketua tim kerja', [kL.length ? h('ol', { class: 'bkp-list' }, kL) : h('p', { class: 'muted', text: 'Rentang kendali seluruh ketua tim masih memadai dan tidak ada jabatan ketua yang lowong.' })]);
    if (P.gabung.length) sec('4. Penggabungan PJ', [h('ol', { class: 'bkp-list' }, P.gabung.map(function (g) {
      return li('Pertimbangkan penggabungan PJ ' + g.units.map(function (u) { return u.nama; }).join(' dan ') + '.', 'Keduanya berbeban rendah (indeks ' + g.units.map(function (u) { return fmt(u.indeks, 2); }).join(' dan ') + '; alokasi ideal ±' + g.n + ' pegawai bersama). Pegawai selebihnya menjadi sumber pemerataan.');
    }))]);
    var mutTbl = function (M, ket) {
      return M.length ? h('div', { class: 'tbl-wrap' }, h('table', { class: 'tbl bk-tbl' }, h('thead', {}, h('tr', {}, ['Dari', 'Ke', 'Jumlah', 'Jabatan yang dapat dialihkan (tersedia)'].map(function (x) { return h('th', { text: x }); }))),
        h('tbody', {}, M.map(function (m) { return h('tr', {}, h('td', { text: (ket || '') + m.dari.nama }), h('td', { text: (ket || '') + m.ke.nama }), h('td', { class: 'num', text: String(m.n) }), h('td', { text: m.jab || '—' })); })))) : h('p', { class: 'muted', text: 'Tidak ada pemerataan yang diperlukan.' });
    };
    var kurang = A.subs.filter(function (u) { return u._kurang > 0; });
    sec((P.gabung.length ? '5' : '4') + '. Pemerataan pegawai antar-PJ substansi', [mutTbl(P.mutasi),
      h('div', { class: 'hint', text: 'Hanya pegawai pelaksana dan alih daya (bukan PJ/ketua) yang diusulkan dialihkan; jabatan fungsional mengikuti bidang keahliannya. Laksanakan bertahap.' + (kurang.length ? ' Kekurangan yang belum tertutup: ' + kurang.map(function (u) { return u.nama + ' ±' + u._kurang; }).join(', ') + ' — dipenuhi melalui usulan formasi atau tenaga pendukung.' : '') })]);
    if (P.tu) sec((P.gabung.length ? '6' : '5') + '. Subbagian Tata Usaha', [mutTbl(P.tu.mutasi, 'Fungsi '), h('div', { class: 'hint', text: 'Dihitung dari jam ABK per fungsi (termasuk tugas rutin di luar RO bila sudah ditambahkan).' })]);
    var n0 = P.gabung.length ? 7 : 6; if (!P.tu) n0--;
    sec(n0 + '. Susunan usulan', [h('div', { class: 'tbl-wrap' }, h('table', { class: 'tbl bk-tbl' }, h('thead', {}, h('tr', {}, ['Tim kerja', 'Unit', 'Usulan', 'Pegawai efektif', 'Target'].map(function (x) { return h('th', { text: x }); }))),
      h('tbody', {}, P.usulan.map(function (r, i) {
        return h('tr', { class: r.baru ? 'bkp-baru' : '' }, h('td', { text: i && P.usulan[i - 1].tim === r.tim ? '' : r.tim }), h('td', { text: r.unit }), h('td', { text: r.status }), h('td', { class: 'num', text: String(r.now) }),
          h('td', { class: 'num', text: String(r.target) + (r.target !== r.now ? ' (' + (r.target > r.now ? '+' : '') + (r.target - r.now) + ')' : '') }));
      }))))]);
    sec((n0 + 1) + '. Tahapan dan catatan', [h('ol', { class: 'bkp-list' }, [
      li('Tahap 1 — validasi.', 'Bahas norma waktu dan volume kegiatan ABK bersama setiap PJ, ketua tim, dan Kepala Subdirektorat; perbarui data di menu Daftar program & kegiatan sehingga rekomendasi ini ikut menyesuaikan.'),
      li('Tahap 2 — penetapan penugasan.', 'Tetapkan PJ baru, ketua tim, dan penggabungan melalui revisi nota dinas tim kerja; perbarui menu Tim Kerja.'),
      li('Tahap 3 — pemerataan pegawai.', 'Alihkan pegawai pelaksana secara bertahap (mis. separuh pada semester pertama) dengan memperhatikan kompetensi dan minat pegawai.'),
      li('Tahap 4 — formasi.', 'Kekurangan yang tidak tertutup oleh pemerataan diusulkan melalui kebutuhan formasi (lihat menu ABK vs Peta Jabatan).'),
      li('Catatan.', 'Bila kandidat ketua berasal dari PJ, jabatan PJ yang ditinggalkan perlu diisi kembali. Kandidat disusun otomatis dari jenjang jabatan, kelas, dan golongan sebagai bahan pertimbangan pimpinan — bukan penilaian kinerja atau kompetensi. Ambang rentang kendali: ' + BKP.spanPj + ' pegawai per PJ, ' + BKP.timMax + ' pegawai dan ' + BKP.pjPerKetua + ' PJ per ketua tim, ' + BKP.spanKasubbag + ' bawahan langsung untuk Kepala Subbagian.')
    ])]);
    return out;
  }
  function renderBkPenataan(A) {
    var P = bkPenataan(A), box = clear($('bkPenataanBody'));
    var head = h('div', { class: 'card-h' }, h('div', {}, h('h3', { style: 'margin:0', text: 'Rekomendasi penataan tim kerja' }),
      h('div', { class: 'hint', text: 'Disusun otomatis dari analisis beban kerja (ABK) dan susunan tim kerja · ' + new Date().toLocaleDateString('id-ID', { dateStyle: 'long' }) })),
      P.kosong ? null : h('div', { class: 'row' }, h('button', { type: 'button', class: 'btn primary sm', text: 'Cetak PDF', onclick: function () { bkpPrint(A, P); } })));
    if (P.kosong) { append(box, [head, h('div', { class: 'na', text: 'Jam kerja ABK belum diisi. Lengkapi melalui menu ABK › Estimasi jam kerja agar rekomendasi dapat disusun.' })]); return; }
    append(box, [head, h('div', { class: 'msg warn', text: 'Bahan pembahasan, bukan keputusan. Angka ABK masih berupa estimasi yang perlu divalidasi oleh setiap PJ.' })].concat(bkpIsi(A, P)));
  }
  function bkpPrint(A, P) {
    var by = (S.user && (S.user.nama || S.user.username)) || '', at = new Date().toLocaleString('id-ID', { dateStyle: 'long', timeStyle: 'short' });
    loading(true);
    withToken('apiLogReport', 'pdf', { names: true, filter: 'Rekomendasi penataan tim kerja' }).then(function () {
      var area = clear($('printArea'));
      area.appendChild(h('div', { class: 'rp bkp-print' }, h('div', { class: 'rp-head' }, h('div', {}, h('div', { class: 'rp-title', text: 'Rekomendasi Penataan Tim Kerja' }), h('div', { class: 'rp-sub', text: ((S.meta && S.meta.satker) || 'Direktorat Pembelajaran dan Kemahasiswaan') + ' · berdasarkan analisis beban kerja dan susunan tim kerja' })),
        h('div', { class: 'rp-meta' }, h('div', { class: 'rp-conf', text: 'RAHASIA' }), h('div', { text: 'Dicetak oleh ' + by }), h('div', { text: at }))),
        h('div', {}, bkpIsi(A, P, true)), h('div', { class: 'rp-foot', text: 'RAHASIA — bahan pembahasan internal, bukan keputusan. Dicetak oleh ' + by + ', ' + at + '.' })));
      document.body.classList.add('printing');
      var done = function () { document.body.classList.remove('printing'); clear($('printArea')); window.removeEventListener('afterprint', done); };
      window.addEventListener('afterprint', done); setTimeout(function () { window.print(); }, 150);
    }).catch(function (e) { toast(e.message); }).finally(function () { loading(false); });
  }
  function bkResumeData(A) {
    var d = S.bk, m = d.meta, k = A.jamKal, R = [], sub = function (t, items) { R.push({ t: t, items: items.filter(Boolean) }); };
    var totPagu = d.items.reduce(function (a, it) { return a + bkNum(it.pagu); }, 0), subPagu = A.subs.reduce(function (a, u) { return a + u.pagu; }, 0);
    var totJamSub = A.subTotJ, nRO = d.items.filter(function (it) { return it.kode_ro !== 'NON-RO'; }).length, tuJ = A.tuF ? A.tuF.totJ + A.tuF.lain : 0;
    sub('Dasar dan metode', ['Data sebaran program: ' + (m.dasar || '-') + (m.tahun ? ' (TA ' + m.tahun + ')' : '') + '; ' + nRO + ' baris rincian output dengan pagu ' + bkRp(totPagu) + '.',
      'Penempatan pegawai mengikuti Tim Kerja yang tersinkron dengan Daftar Nominatif; pegawai efektif tidak termasuk tugas belajar meninggalkan tugas dan BKO.',
      k ? 'Jam kerja efektif ' + k.tahun + ': ' + k.hariKerja + ' hari kerja (setelah ' + k.liburWD + ' libur nasional dan ' + k.cutiWD + ' cuti bersama pada hari kerja) × ' + fmt(k.jamHari, 1) + ' jam × ' + (100 - k.allowance) + '% = ' + fmt(k.jamEfektif) + ' jam per pegawai per tahun.' : 'Jam kerja efektif ' + fmt(A.jamEf) + ' jam per pegawai per tahun.',
      'Indeks beban = ' + A.wp + '% rasio pagu per pegawai + ' + A.wk + '% rasio skor kegiatan per pegawai terhadap rata-rata PJ substansi; ABK = Σ (norma waktu × volume) setiap tahapan kegiatan.']);
    var tinggi = A.subs.filter(function (u) { return u.status === 'Tinggi'; }).sort(function (a, b) { return b.indeks - a.indeks; }), rendah = A.subs.filter(function (u) { return u.status === 'Rendah'; }).sort(function (a, b) { return a.indeks - b.indeks; });
    sub('Gambaran umum', ['Pagu PJ substansi ' + bkMiliar(subPagu) + ' (' + pctTxt(pct(subPagu, totPagu)) + ') dikelola ' + A.subTotE + ' pegawai efektif pada ' + A.subs.length + ' PJ; Subbagian Tata Usaha ' + bkMiliar(totPagu - subPagu) + ' dengan ' + (A.tu ? A.tu.ef : 0) + ' pegawai efektif.',
      totJamSub ? 'Beban kerja terukur PJ substansi ' + fmt(totJamSub) + ' jam/tahun (setara ' + fmt(totJamSub / A.jamEf, 1) + ' pegawai); Subbagian TU ' + fmt(tuJ) + ' jam/tahun (setara ' + fmt(tuJ / A.jamEf, 1) + ' pegawai).' : 'Jam kerja ABK belum diisi.']);
    sub('Indeks beban kerja PJ substansi', [tinggi.length ? 'Beban tinggi (indeks ≥ ' + fmt(A.hi, 2) + '): ' + tinggi.map(function (u) { return u.nama + ' (' + fmt(u.indeks, 2) + ')'; }).join('; ') + '.' : 'Tidak ada PJ dengan beban tinggi.',
      rendah.length ? 'Beban rendah (indeks ≤ ' + fmt(A.lo, 2) + '): ' + rendah.map(function (u) { return u.nama + ' (' + fmt(u.indeks, 2) + ')'; }).join('; ') + '.' : 'Tidak ada PJ dengan beban rendah.']);
    var tamb = A.subs.filter(function (u) { return u.jam && u.selAlok < -0.5; }).sort(function (a, b) { return a.selAlok - b.selAlok; }), alih = A.subs.filter(function (u) { return u.jam && u.selAlok > 0.5; }).sort(function (a, b) { return b.selAlok - a.selAlok; });
    sub('Proporsi ideal pegawai PJ substansi (ABK)', [tamb.length ? 'Perlu penguatan: ' + tamb.map(function (u) { return u.nama + ' (' + u.ef + ' → ' + fmt(u.alokasi, 1) + ' pegawai, porsi beban ' + pctTxt(u.pIdeal * 100) + ' vs porsi pegawai ' + pctTxt(u.pEks * 100) + ')'; }).join('; ') + '.' : '',
      alih.length ? 'Dapat menjadi sumber redistribusi: ' + alih.map(function (u) { return u.nama + ' (' + u.ef + ' → ' + fmt(u.alokasi, 1) + ')'; }).join('; ') + '.' : '',
      'Kebutuhan absolut dari kegiatan RO (' + fmt(totJamSub / A.jamEf, 1) + ' pegawai) lebih kecil dari pegawai efektif (' + A.subTotE + ') karena tugas di luar RO belum diukur; penilaian pemerataan menggunakan proporsi ideal.']);
    if (A.tuF && A.tuF.F.length) {
      var Ft = A.tuF.F.filter(function (f) { return f.jam; });
      sub('Subbagian Tata Usaha per fungsi', [Ft.filter(function (f) { return f.sel < -0.5; }).map(function (f) { return 'Fungsi ' + f.nama + ' perlu penguatan (' + f.ef + ' → ' + fmt(f.alokasi, 1) + ' pegawai; kebutuhan ABK ' + fmt(f.keb, 1) + ').'; }).join(' ') || '',
        Ft.filter(function (f) { return f.sel > 0.5; }).map(function (f) { return 'Fungsi ' + f.nama + ' berpotensi dialihkan (' + f.ef + ' → ' + fmt(f.alokasi, 1) + ').'; }).join(' ') || '',
        A.tuF.nonRo ? 'Tugas rutin di luar RO sudah diperhitungkan dengan volume perkiraan; perlu disesuaikan dengan data agenda surat, SAKTI, dan peminjaman kendaraan.' : 'Tugas rutin di luar RO belum diperhitungkan sehingga kebutuhan TU masih terlalu rendah.']);
    }
    if (A.jab.petaOk) {
      var L = A.jab.list, q = function (x) { return L.filter(function (j) { return j.kuadran === x; }); };
      var asn = L.filter(function (j) { return j.k != null && j.jenis !== 'Alih daya'; }), kT = asn.reduce(function (a, j) { return a + j.k; }, 0), bT = asn.reduce(function (a, j) { return a + (j.b || 0); }, 0);
      sub('Perbandingan dengan peta jabatan', ['Formasi peta jabatan ' + fmt(kT) + ' dengan eksisting ' + fmt(bT) + ' (' + (bT - kT >= 0 ? '+' : '') + fmt(bT - kT) + ').',
        q('prioritas').length ? 'Prioritas pemenuhan formasi (kurang dari formasi dan beban di atas alokasi): ' + q('prioritas').map(function (j) { return j.nama; }).join('; ') + '.' : 'Tidak ada jabatan yang sekaligus kurang formasi dan berbeban tinggi.',
        q('beban').length ? 'Formasi terpenuhi tetapi beban di atas alokasi: ' + q('beban').map(function (j) { return j.nama; }).join('; ') + '.' : '',
        q('lebih').length ? 'Melebihi formasi dengan beban di bawah alokasi (kandidat redistribusi): ' + q('lebih').map(function (j) { return j.nama; }).join('; ') + '.' : '',
        q('kosong').length ? 'Formasi belum terisi: ' + q('kosong').map(function (j) { return j.nama + ' (' + j.k + ')'; }).join('; ') + '.' : '']);
      var ag = bkJenisAgg(A), tot = ag.reduce(function (a, r) { return a + r.n; }, 0), g = function (n) { return ag.filter(function (r) { return r.jenis === n; })[0]; };
      sub('Per jenis jabatan', ['Komposisi pegawai (tim kerja dan pimpinan): ' + ag.filter(function (r) { return r.n; }).map(function (r) { return r.jenis + ' ' + r.n + ' (' + pctTxt(pct(r.n, tot)) + ')'; }).join(', ') + '.',
        'Jabatan fungsional: formasi ' + fmt(g('Fungsional').k) + ', eksisting ' + fmt(g('Fungsional').b) + '; jabatan pelaksana: formasi ' + fmt(g('Pelaksana').k) + ', eksisting ' + fmt(g('Pelaksana').b) + '.']);
    }
    var rek = [];
    var pakai = {};
    tamb.forEach(function (u) { var pool = alih.filter(function (x) { return !pakai[x.key]; }); if (!pool.length) pool = alih; var d0 = pool.filter(function (x) { return x.tim === u.tim; })[0] || pool[0];
      if (d0) { pakai[d0.key] = 1; rek.push('Perkuat ' + u.nama + ' ±' + fmt(-u.selAlok, 1) + ' pegawai, antara lain melalui penugasan dari ' + d0.nama + ' (dapat dialihkan ±' + fmt(d0.selAlok, 1) + ').'); } });
    if (A.jab.petaOk) A.jab.list.filter(function (j) { return j.kuadran === 'prioritas'; }).slice(0, 5).forEach(function (j) { rek.push('Usulkan pemenuhan formasi ' + j.nama + ' (formasi ' + j.k + ', eksisting ' + j.b + ').'); });
    rek.push('Validasi norma waktu dan volume kegiatan bersama setiap PJ, lalu tambahkan tugas di luar RO agar kebutuhan absolut dapat dibandingkan langsung dengan jumlah pegawai.');
    rek.push('Gunakan hasil ini sebagai bahan pembahasan penataan tim kerja dan usulan kebutuhan formasi, bukan sebagai keputusan final.');
    sub('Rekomendasi', rek);
    return R;
  }
  function renderBkResume(A) {
    var R = bkResumeData(A), box = clear($('bkResumeBody'));
    append(box, [h('div', { class: 'card-h' }, h('div', {}, h('h3', { style: 'margin:0', text: 'Resume hasil analisis beban kerja' }), h('div', { class: 'hint', text: 'Disusun otomatis dari data saat ini · ' + new Date().toLocaleDateString('id-ID', { dateStyle: 'long' }) })),
      h('div', { class: 'row' }, h('button', { type: 'button', class: 'btn ghost sm', text: 'Salin teks', onclick: function () {
        var txt = 'RESUME HASIL ANALISIS BEBAN KERJA\n' + R.map(function (s, i) { return '\n' + (i + 1) + '. ' + s.t.toUpperCase() + '\n' + s.items.map(function (x, j) { return '   ' + String.fromCharCode(97 + j) + '. ' + x; }).join('\n'); }).join('\n');
        (navigator.clipboard ? navigator.clipboard.writeText(txt) : Promise.reject()).then(function () { toast('Resume disalin.'); }).catch(function () { toast('Tidak dapat menyalin otomatis.'); });
      } }), h('button', { type: 'button', class: 'btn primary sm', text: 'Cetak PDF', onclick: function () { bkResumePrint(R); } })))]);
    box.appendChild(h('ol', { class: 'bk-resume' }, R.map(function (s) { return h('li', {}, h('b', { text: s.t }), h('ol', { type: 'a' }, s.items.map(function (x) { return h('li', { text: x }); }))); })));
  }
  function bkResumePrint(R) {
    var by = (S.user && (S.user.nama || S.user.username)) || '', at = new Date().toLocaleString('id-ID', { dateStyle: 'long', timeStyle: 'short' });
    loading(true);
    withToken('apiLogReport', 'pdf', { names: false, filter: 'Resume analisis beban kerja' }).then(function () {
      var area = clear($('printArea'));
      area.appendChild(h('div', { class: 'rp' }, h('div', { class: 'rp-head' }, h('div', {}, h('div', { class: 'rp-title', text: 'Resume Hasil Analisis Beban Kerja' }), h('div', { class: 'rp-sub', text: (S.meta && S.meta.satker) || '' })),
        h('div', { class: 'rp-meta' }, h('div', { class: 'rp-conf', text: 'RAHASIA' }), h('div', { text: 'Dicetak oleh ' + by }), h('div', { text: at }))),
        h('ol', { class: 'bk-resume' }, R.map(function (s) { return h('li', {}, h('b', { text: s.t }), h('ol', { type: 'a' }, s.items.map(function (x) { return h('li', { text: x }); }))); })),
        h('div', { class: 'rp-foot', text: 'RAHASIA — dokumen internal. Dicetak oleh ' + by + ', ' + at + '.' })));
      document.body.classList.add('printing');
      var done = function () { document.body.classList.remove('printing'); clear($('printArea')); window.removeEventListener('afterprint', done); };
      window.addEventListener('afterprint', done); setTimeout(function () { window.print(); }, 150);
    }).catch(function (e) { toast(e.message); }).finally(function () { loading(false); });
  }
  function renderBkTu(A) {
    var tu = A.tu, t = clear($('tblBkTuF')), w = clear($('bkTuWarn'));
    show($('btnBkNonRo'), !!S.bk.canEdit && !!tu);
    if (!tu) { $('bkTuNote').textContent = 'Subbagian Tata Usaha tidak ditemukan di Tim Kerja.'; return; }
    var nonRo = tu.items.filter(function (it) { return it.kode_ro === 'NON-RO'; }).length;
    var T = A.tuF, F = T.F, lain = T.lain, lainT = T.lainT, kas = T.kas, totJ = T.totJ, totE = T.totE;
    $('bkTuNote').textContent = 'Tahapan kegiatan TU dipetakan ke fungsi sesuai Tim Kerja. Kebutuhan = Σ jam ÷ ' + fmt(A.jamEf) + ' jam; alokasi ideal = proporsi ideal × ' + totE + ' pegawai efektif fungsi. Kepala Subbagian tidak dihitung dalam fungsi (koordinasi).';
    show(w, !nonRo);
    if (!nonRo) append(w, [h('b', { text: 'Tugas rutin di luar RO belum ditambahkan. ' }), 'Persuratan, layanan kepegawaian, verifikasi perjalanan dinas, kendaraan dinas, kebersihan, dan layanan pimpinan adalah beban utama TU tetapi tidak tercantum sebagai RO, sehingga kebutuhan TU tampak kecil. ' + (S.bk.canEdit ? 'Gunakan tombol "Tambahkan tugas rutin TU di luar RO".' : '')]);
    var cols = ['Fungsi', 'Σ jam/tahun', 'Kebutuhan ABK', 'Pegawai efektif', 'Selisih ABK', 'Proporsi ideal', 'Proporsi eksisting', 'Alokasi ideal', 'Selisih alokasi', 'Keterangan'];
    append(t, h('thead', {}, h('tr', {}, cols.map(function (c, i) { return h('th', { class: (i && i < 9 ? 'num ' : '') + (i ? 'nw' : ''), text: c }); }))));
    var tb = h('tbody'), sg = function (v) { return (v > 0 ? '+' : '') + fmt(v, 1); };
    F.forEach(function (f) {
      var ket = !f.jam ? 'Belum ada jam kerja' : f.selKeb < -0.5 ? '▲ Kurang ±' + fmt(-f.selKeb, 1) + ' (ABK)' : f.sel < -0.5 ? '▲ Tambah ±' + fmt(-f.sel, 1) : f.sel > 0.5 ? '▼ Alihkan ±' + fmt(f.sel, 1) : 'Proporsional';
      tb.appendChild(h('tr', { class: 'nom-row', title: f.tahap.map(function (x) { return x[0] + ' · ' + x[1] + ': ' + x[2] + ' jam × ' + x[3] + ' ' + x[4]; }).join('\n'), onclick: function () { bkTuDetail(f, A); } },
        h('td', { class: 'bk-unit' }, h('b', { text: f.nama }), h('div', { class: 'unit-split', text: f.n + ' anggota' + (f.ef !== f.n ? ' (' + f.ef + ' efektif)' : '') + ' · ' + f.tahap.length + ' tahapan' })),
        h('td', { class: 'num', text: f.jam ? fmt(f.jam) : '—' }), h('td', { class: 'num', text: f.jam ? fmt(f.keb, 1) : '—' }), h('td', { class: 'num', text: f.ef }), h('td', { class: 'num', text: f.jam ? sg(f.selKeb) : '—' }),
        h('td', { class: 'num', text: f.jam ? pctTxt(f.pIdeal * 100) : '—' }), h('td', { class: 'num', text: pctTxt(f.pEks * 100) }), h('td', { class: 'num', text: f.jam ? fmt(f.alokasi, 1) : '—' }), h('td', { class: 'num', text: f.jam ? sg(f.sel) : '—' }),
        h('td', { class: 'nw' }, h('span', { class: 'st ' + (!f.jam ? 'muted' : f.selKeb < -0.5 || f.sel < -0.5 ? 'kurang' : f.sel > 0.5 ? 'lebih' : 'pas'), text: ket }))));
    });
    if (lain) tb.appendChild(h('tr', {}, h('td', {}, h('b', { text: 'Belum terpetakan ke fungsi' }), h('div', { class: 'unit-split', text: lainT.slice(0, 4).join('; ') })), h('td', { class: 'num', text: fmt(lain) }), h('td', { class: 'num', text: fmt(lain / A.jamEf, 1) }), h('td', { colspan: 7, class: 'hint', text: 'Atur kolom fungsi pada rincian tahapan (Daftar program & kegiatan › Ubah).' })));
    tb.appendChild(h('tr', {}, h('td', {}, h('b', { text: 'Kepala Subbagian' }), h('div', { class: 'unit-split', text: 'koordinasi & pembinaan — tidak dihitung dalam fungsi' })), h('td', { class: 'num', text: '—' }), h('td', { class: 'num', text: '—' }), h('td', { class: 'num', text: kas.filter(bkEfektif).length }), h('td', { colspan: 6 })));
    tb.appendChild(h('tr', { class: 'tr-total' }, h('td', {}, h('b', { text: 'Total Subbagian Tata Usaha' })), h('td', { class: 'num', text: fmt(totJ + lain) }), h('td', { class: 'num', text: fmt((totJ + lain) / A.jamEf, 1) }),
      h('td', { class: 'num', text: tu.ef }), h('td', { class: 'num', text: sg(tu.ef - (totJ + lain) / A.jamEf) }), h('td', { class: 'num', text: '100%' }), h('td', { class: 'num', text: '100%' }), h('td', { class: 'num', text: totE }), h('td'), h('td')));
    t.appendChild(tb);
  }
  function bkTuDetail(f, A) {
    openModal([h('h3', { text: 'Fungsi ' + f.nama }), h('p', { class: 'hint', text: f.n + ' anggota · ' + fmt(f.jam) + ' jam/tahun · kebutuhan ' + fmt(f.keb, 1) + ' pegawai' }),
      f.tahap.length ? h('table', { class: 'tbl' }, h('thead', {}, h('tr', {}, ['Kode', 'Tahapan', 'Norma (jam)', 'Volume', 'Jam/tahun'].map(function (c) { return h('th', { text: c }); }))),
        h('tbody', {}, f.tahap.map(function (x) { return h('tr', {}, h('td', { class: 'nw', text: x[0] }), h('td', { text: x[1] }), h('td', { class: 'num', text: fmt(x[2], 2) }), h('td', { class: 'num nw', text: fmt(x[3]) + ' ' + x[4] }), h('td', { class: 'num', text: fmt(x[2] * x[3]) })); }))) : h('p', { class: 'muted', text: 'Belum ada tahapan.' }),
      h('h4', { text: 'Anggota' }), h('ul', {}, f.rows.map(function (r) { return h('li', { text: r.nama + ' — ' + r.jabatan + (bkEfektif(r) ? '' : ' (tidak dihitung: ' + r.kedudukan + ')') }); })),
      h('div', { class: 'row end' }, h('button', { class: 'btn primary', text: 'Tutup', onclick: closeModal }))]);
    $('modalCard').classList.add('wide');
  }
  $('btnBkNonRo').addEventListener('click', function () {
    var tu = S.bkA.tu; if (!tu) return;
    var ada = tu.items.filter(function (it) { return it.kode_ro === 'NON-RO'; }).map(function (it) { return it.program; });
    var nPeg = S.bkTim.rows.length, list = bkNonRoTU(nPeg).filter(function (x) { return ada.indexOf('Tugas rutin TU: ' + x[1]) < 0; });
    var fl = function (k) { return (BK_FUNGSI.filter(function (f) { return f[0] === k; })[0] || [])[1]; };
    if (!list.length) return toast('Tugas rutin TU di luar RO sudah ditambahkan. Ubah melalui Daftar program & kegiatan.');
    var err = h('div', { class: 'msg err hidden' });
    openModal([h('h3', { text: 'Tambahkan tugas rutin TU di luar RO' }),
      h('p', { class: 'hint', text: 'Estimasi awal dengan volume perkiraan (' + nPeg + ' pegawai pada Tim Kerja; jumlah surat, SPPD, SPM, kendaraan, dan petugas kebersihan diasumsikan). Sesuaikan volume dengan data riil — misalnya buku agenda surat, SAKTI, dan sistem peminjaman — melalui Daftar program & kegiatan › Ubah.' }),
      h('div', { class: 'tbl-wrap', style: 'max-height:50vh' }, h('table', { class: 'tbl' }, h('thead', {}, h('tr', {}, ['Fungsi', 'Tahapan', 'Norma (jam)', 'Volume', 'Jam/tahun'].map(function (c) { return h('th', { text: c }); }))),
        h('tbody', {}, [].concat.apply([], list.map(function (x) { return x[2].map(function (r, i) { return h('tr', {}, h('td', { text: i ? '' : fl(x[0]) }), h('td', { text: r[0] }), h('td', { class: 'num', text: fmt(r[1], 2) }), h('td', { class: 'num nw', text: fmt(r[2]) + ' ' + r[3] }), h('td', { class: 'num', text: fmt(r[1] * r[2]) })); }); }))))),
      h('p', {}, h('b', { text: 'Total: ' + fmt(list.reduce(function (a, x) { return a + x[2].reduce(function (b, r) { return b + r[1] * r[2]; }, 0); }, 0)) + ' jam/tahun' })), err,
      h('div', { class: 'row end' }, h('button', { class: 'btn ghost', text: 'Batal', onclick: closeModal }), h('button', { class: 'btn primary', text: 'Tambahkan ' + list.length + ' kegiatan', onclick: function () {
        loading(true);
        list.reduce(function (p, x) {
          return p.then(function () { return withToken('apiSaveBebanItem', { kode_ro: 'NON-RO', ro: 'Tugas rutin di luar rincian output', program: 'Tugas rutin TU: ' + x[1], kegiatan: 'Estimasi awal tugas rutin Fungsi ' + fl(x[0]) + ' (di luar RO).',
            pagu: '0', unit_tim: tu.tim, unit_sub: '', bobot: '2', jml_kegiatan: '1', rincian_jam: JSON.stringify({ j: 'tu', t: x[2].map(function (r) { return r.concat([x[0]]); }), c: 'estimasi awal tugas rutin non-RO' }) }); });
        }, Promise.resolve()).then(function () { closeModal(); toast(list.length + ' tugas rutin TU ditambahkan.'); loadBeban(); }).catch(function (e) { msg(err, e.message, 'err'); }).finally(function () { loading(false); });
      } }))]);
    $('modalCard').classList.add('wide', 'xwide');
  });
  function renderBkAbkCharts(A, subs) {
    BK_CHARTS.forEach(function (c) { try { c.destroy(); } catch (e) {} }); BK_CHARTS = [];
    var us = subs.filter(function (u) { return u.jam > 0; }).sort(function (a, b) { return b.jam - a.jam; });
    ['bkChart4', 'bkChart5'].forEach(function (id) { clear($(id)); });
    if (!us.length) { $('bkChart4Note').textContent = 'Belum ada estimasi jam kerja.'; return; }
    $('bkChart4Note').textContent = 'Kebutuhan (ABK) = Σ jam ÷ ' + fmt(A.jamEf) + ' jam; alokasi ideal = proporsi ideal × pegawai efektif saat ini.';
    var SER = [['Pegawai efektif', '#0069F6'], ['Alokasi ideal', '#E8730C'], ['Kebutuhan ABK (kegiatan RO)', '#9AA3AE']];
    append(clear($('bkLegend4')), SER.map(function (x) { return h('span', {}, h('i', { class: 'lg-dot', style: 'background:' + x[1] }), ' ' + x[0]); }));
    var mk = function (boxId, sets, fmtv, aria) {
      var box = $(boxId); box.style.height = Math.max(240, us.length * (sets.length * 15 + 22) + 70) + 'px';
      var cv = h('canvas', { role: 'img', 'aria-label': aria }); box.appendChild(cv);
      var o = baseOpts(true); o.scales.x.ticks.precision = undefined; o.plugins.legend = { display: false }; o.plugins.tooltip.displayColors = true;
      o.scales.y.ticks.callback = function (v) { var l = String(us[v].nama); return l.length > 44 ? l.slice(0, 43) + '…' : l; };
      o.plugins.tooltip.callbacks.title = function (it) { return us[it[0].dataIndex].nama; };
      o.plugins.tooltip.callbacks.label = function (ctx) { return ctx.dataset.label + ': ' + fmtv(ctx.raw); };
      BK_CHARTS.push(new Chart(cv, { type: 'bar', options: o, plugins: [VALUE_LABELS], data: { labels: us.map(function (u) { return u.nama; }), datasets: sets.map(function (st) {
        return { label: st[0], data: us.map(st[2]), backgroundColor: st[1], borderRadius: 3, borderSkipped: 'start', maxBarThickness: 13, categoryPercentage: .8, barPercentage: .92, borderColor: '#fff', borderWidth: { top: 1, bottom: 1 } };
      }) } }));
    };
    mk('bkChart4', [[SER[0][0], SER[0][1], function (u) { return u.ef; }], [SER[1][0], SER[1][1], function (u) { return Math.round(u.alokasi * 10) / 10; }], [SER[2][0], SER[2][1], function (u) { return Math.round(u.kebutuhan * 10) / 10; }]],
      function (v) { return fmt(v, 1) + ' pegawai'; }, 'Pegawai efektif dibandingkan kebutuhan');
    append(clear($('bkLegend5')), [['Proporsi eksisting (pegawai)', '#0069F6'], ['Proporsi ideal (beban kerja)', '#E8730C']].map(function (x) { return h('span', {}, h('i', { class: 'lg-dot', style: 'background:' + x[1] }), ' ' + x[0]); }));
    mk('bkChart5', [['Proporsi eksisting', '#0069F6', function (u) { return Math.round(u.pEks * 1000) / 10; }], ['Proporsi ideal', '#E8730C', function (u) { return Math.round(u.pIdeal * 1000) / 10; }]],
      function (v) { return pctTxt(v); }, 'Proporsi ideal dibandingkan eksisting');
  }
  /** Isi rincian jam kerja dengan penaksir (estimasi awal) untuk kegiatan yang belum berestimasi. */
  $('btnBkEstimasi').addEventListener('click', function () {
    var items = S.bk.items, timpa = h('input', { type: 'checkbox' }), body = h('div'), btn = h('button', { class: 'btn primary', text: 'Simpan estimasi' }), err = h('div', { class: 'msg err hidden' });
    var um = {}; S.bkA.units.forEach(function (u) { um[u.key] = u; });
    var calc = function () {
      var list = items.filter(function (it) { return timpa.checked || !bkNum(it.jam_kerja); }).map(function (it) { var u = um[it._unit]; return { it: it, u: u, e: bkEstimasi(it, items, !!(u && u.tu)) }; });
      var tot = list.reduce(function (a, x) { return a + x.e.jam; }, 0);
      append(clear(body), [h('p', { class: 'hint', text: list.length + ' kegiatan akan diisi · Σ ' + fmt(tot) + ' jam (setara ' + fmt(tot / S.bkA.jamEf, 1) + ' pegawai). Rincian tahapan dapat diubah per kegiatan setelah disimpan (Daftar program & kegiatan › Ubah).' }),
        h('div', { class: 'tbl-wrap', style: 'max-height:48vh' }, h('table', { class: 'tbl' }, h('thead', {}, h('tr', {}, ['Kode RO', 'Program', 'Penanggung jawab', 'Jenis (templat)', 'Jam/tahun', 'Setara pegawai', 'Catatan'].map(function (c) { return h('th', { text: c }); }))),
          h('tbody', {}, list.map(function (x) { return h('tr', {}, h('td', { class: 'nw', text: x.it.kode_ro }), h('td', { class: 'wraptxt', text: x.it.program || x.it.ro }), h('td', { class: 'wraptxt', text: x.u ? x.u.nama : '—' }),
            h('td', { text: BK_JENIS[x.e.jenis].label }), h('td', { class: 'num', text: fmt(x.e.jam) }), h('td', { class: 'num', text: fmt(x.e.jam / S.bkA.jamEf, 2) }), h('td', { class: 'hint', text: x.e.catatan })); }))))]);
      btn.disabled = !list.length; return list;
    };
    timpa.addEventListener('change', calc);
    btn.addEventListener('click', function () {
      var list = calc(); if (!list.length) return;
      loading(true);
      withToken('apiSaveBebanJamBulk', list.map(function (x) { return { id: x.it.id, rincian_jam: JSON.stringify({ j: x.e.jenis, t: x.e.tahap, c: x.e.catatan }), jml_kegiatan: x.e.jml !== bkNum(x.it.jml_kegiatan) ? String(x.e.jml) : '' }; }))
        .then(function (r) { closeModal(); toast('Estimasi jam kerja ' + r.jumlah + ' kegiatan tersimpan.'); loadBeban(); }).catch(function (e) { msg(err, e.message, 'err'); }).finally(function () { loading(false); });
    });
    openModal([h('h3', { text: 'Isi estimasi jam kerja otomatis' }),
      h('p', { class: 'hint', text: 'Jam kerja = Σ (norma waktu tahapan × volume). Templat dipilih otomatis dari jenis kegiatan (bantuan pemerintah, bimtek/pembinaan, ajang, layanan administrasi, regulasi, layanan dukungan manajemen) dan volume dari target RO. Norma waktu adalah estimasi awal; validasi dengan PJ masing-masing.' }),
      h('label', { class: 'opt' }, timpa, ' Timpa juga kegiatan yang sudah memiliki jam kerja'), body, err,
      h('div', { class: 'row end' }, h('button', { class: 'btn ghost', text: 'Batal', onclick: closeModal }), btn)]);
    $('modalCard').classList.add('wide', 'xwide'); calc();
  });
  function renderBkMetode(A) {
    append(clear($('bkMetodeBody')), [h('h3', { style: 'margin-top:0', text: 'Metode perhitungan' }),
      h('ol', {}, [
        'Unit analisis: setiap penanggung jawab (PJ) substansi pada Tim Kerja Pembelajaran, Kemahasiswaan, dan Penjaminan Mutu sesuai nota dinas tim kerja. Subbagian Tata Usaha dianalisis terpisah sebagai dukungan manajemen.',
        'Pegawai efektif = anggota PJ (termasuk PJ) yang tidak sedang tugas belajar meninggalkan tugas dan tidak BKO di tempat lain, mengikuti Daftar Nominatif.',
        'Skor kegiatan setiap baris = bobot kompleksitas (1–5; otomatis 3 untuk bantuan pemerintah, 2 untuk lainnya) × jumlah kegiatan (otomatis dihitung dari rincian "meliputi …", dapat diubah).',
        'Rasio anggaran = (pagu PJ ÷ pegawai efektif) ÷ rata-rata seluruh PJ substansi. Rasio kegiatan = (skor PJ ÷ pegawai efektif) ÷ rata-rata.',
        'Indeks beban = (' + A.wp + '% × rasio anggaran + ' + A.wk + '% × rasio kegiatan). Indeks 1,00 = rata-rata; ≥ ' + fmt(A.hi, 2) + ' beban tinggi; ≤ ' + fmt(A.lo, 2) + ' beban rendah.',
        'ABK (opsional): bila estimasi jam kerja per tahun diisi untuk kegiatan, kebutuhan pegawai = Σ jam ÷ ' + fmt(A.jamEf) + ' jam kerja efektif/tahun, dibandingkan dengan pegawai efektif.',
        A.jamKal ? 'Jam kerja efektif ' + A.jamKal.tahun + ' = (' + A.jamKal.senJum + ' hari Senin–Jumat − ' + A.jamKal.liburWD + ' libur nasional − ' + A.jamKal.cutiWD + ' cuti bersama' + (A.jamKal.lain ? ' − ' + A.jamKal.lain + ' hari lain' : '') + ') × ' + fmt(A.jamKal.jamHari, 1) + ' jam × ' + (100 - A.jamKal.allowance) + '% = ' + fmt(A.jamKal.jamEfektif) + ' jam (lihat tab ABK).' : 'Jam kerja efektif ditetapkan manual: ' + fmt(A.jamEf) + ' jam/tahun.'
      ].map(function (x) { return h('li', { text: x }); })),
      h('p', { class: 'hint', text: 'Bobot, jam kerja efektif, dan batas indeks dapat diubah ADMIN/PENGELOLA melalui "Pengaturan analisis". Perubahan anggota PJ dilakukan di tab Tim Kerja; perubahan status pegawai (tugas belajar, BKO) di Daftar Nominatif.' })]);
  }
  /** Perkiraan jumlah kegiatan dari uraian "… meliputi A, B, dan C". */
  function bkCountKeg(txt) {
    var m = String(txt || '').match(/meliputi\s+([\s\S]*)$/i); if (!m) return 1;
    var x = m[1].replace(/\([^)]*\)/g, '').replace(/\.\s*$/, '');
    var parts = x.split(/,\s*|\s+serta\s+/i).map(function (p) { return p.replace(/^(dan|serta)\s+/i, '').trim(); }).filter(function (p) { return p.length > 1; });
    return Math.max(1, Math.min(50, parts.length));
  }
  function bkAutoBobot(txt) { return /bantuan pemerintah|banpem/i.test(txt || '') ? 3 : 2; }
  function bkForm(it) {
    var x = it || {}, inp = function (k, o) { return h('input', Object.assign({ value: x[k] == null ? '' : x[k] }, o || {})); };
    var f = { kode_ro: inp('kode_ro', { maxlength: 30 }), ro: inp('ro', { maxlength: 300 }), target: inp('target', { inputmode: 'decimal' }), satuan: inp('satuan', { maxlength: 40 }),
      pagu: inp('pagu', { inputmode: 'numeric' }), program: inp('program', { maxlength: 400 }), kegiatan: h('textarea', { rows: 3, maxlength: 1500 }, x.kegiatan || ''),
      jml_kegiatan: inp('jml_kegiatan', { type: 'number', min: 1, max: 200 }), jam_kerja: inp('jam_kerja', { type: 'number', min: 0, placeholder: 'opsional, untuk ABK' }), catatan: inp('catatan', { maxlength: 300 }) };
    var bob = h('select', {}, [[1, '1 — sederhana'], [2, '2 — sedang'], [3, '3 — kompleks (mis. bantuan pemerintah)'], [4, '4 — sangat kompleks'], [5, '5 — luar biasa']].map(function (o) { return h('option', { value: String(o[0]), text: o[1] }); }));
    bob.value = String(x.bobot || bkAutoBobot(x.kegiatan || ''));
    setTimeout(function () { drawR(); }, 0);
    if (!it) f.jml_kegiatan.value = '1';
    var unit = h('select', {}); bkUnitOptions(unit, x._unit || '', false);
    unit.addEventListener('change', function () { drawR(); });
    var rinc = null; try { rinc = x.rincian_jam ? JSON.parse(x.rincian_jam) : null; } catch (e) { rinc = null; }
    var rows = rinc ? rinc.t.map(function (r) { return r.slice(); }) : [], jenisSel = h('select', {}, Object.keys(BK_JENIS).map(function (k) { return h('option', { value: k, text: BK_JENIS[k].label }); }));
    jenisSel.value = rinc ? rinc.j : 'manual';
    var rTbl = h('table', { class: 'tbl rinc-tbl' }), rTot = h('b');
    var drawR = function () {
      clear(rTbl);
      var isTu = /Tata Usaha/.test(unit.value);
      rTbl.appendChild(h('thead', {}, h('tr', {}, ['Tahapan', 'Norma (jam)', 'Volume', 'Satuan'].concat(isTu ? ['Fungsi TU'] : []).concat(['Jam', '']).map(function (c) { return h('th', { text: c }); }))));
      var tb = h('tbody');
      rows.forEach(function (r, i) {
        var cell = function (k, o) { var el = h('input', Object.assign({ value: r[k] }, o)); el.addEventListener('input', function () { r[k] = k === 0 || k === 3 ? el.value : el.value; upd(); }); return el; };
        var sub = h('td', { class: 'num', text: fmt(bkNum(r[1]) * bkNum(r[2])) });
        r._sub = sub;
        tb.appendChild(h('tr', {}, h('td', {}, cell(0, { maxlength: 160 })), h('td', { style: 'width:90px' }, cell(1, { type: 'number', step: '0.05', min: 0 })), h('td', { style: 'width:90px' }, cell(2, { type: 'number', step: '1', min: 0 })),
          h('td', { style: 'width:110px' }, cell(3, { maxlength: 30 })),
          isTu ? h('td', { style: 'width:150px' }, (function () { var sl = h('select', {}, [h('option', { value: '', text: 'otomatis' })].concat(BK_FUNGSI.map(function (f) { return h('option', { value: f[0], text: f[1] }); }))); sl.value = r[4] || ''; sl.addEventListener('change', function () { r[4] = sl.value; }); return sl; })()) : null, sub, h('td', {}, h('button', { type: 'button', class: 'btn ghost sm', text: '×', title: 'Hapus tahapan', onclick: function () { rows.splice(i, 1); drawR(); } }))));
      });
      rTbl.appendChild(tb); upd();
    };
    var upd = function () {
      var tot = 0; rows.forEach(function (r) { var v = bkNum(r[1]) * bkNum(r[2]); tot += v; if (r._sub) r._sub.textContent = fmt(v); });
      rTot.textContent = rows.length ? 'Σ ' + fmt(Math.round(tot)) + ' jam/tahun (setara ' + fmt(tot / (S.bkA ? S.bkA.jamEf : 1250), 2) + ' pegawai)' : 'Belum ada rincian — isi jam kerja langsung atau gunakan templat.';
      f.jam_kerja.disabled = rows.length > 0; if (rows.length) f.jam_kerja.value = String(Math.round(tot));
    };
    var applyTpl = function () {
      if (jenisSel.value === 'manual') { if (!rows.length) rows.push(['Tahapan', 0, 1, 'kegiatan']); drawR(); return; }
      var cur = { kode_ro: f.kode_ro.value, ro: f.ro.value, program: f.program.value, kegiatan: f.kegiatan.value, target: f.target.value, satuan: f.satuan.value, pagu: f.pagu.value, jml_kegiatan: f.jml_kegiatan.value };
      var u = S.bkA.units.filter(function (z) { return z.key === unit.value; })[0], e = bkEstimasi(cur, S.bk.items.map(function (z) { return z.id === x.id ? Object.assign({}, z, cur) : z; }), !!(u && u.tu));
      if (jenisSel.value !== e.jenis) { var save = bkDetectJenis; bkDetectJenis = function () { return jenisSel.value; }; e = bkEstimasi(cur, S.bk.items, !!(u && u.tu)); bkDetectJenis = save; }
      rows = e.tahap.map(function (r) { return r.slice(); }); drawR();
    };
    var err = h('div', { class: 'msg err hidden' }), full = { style: 'grid-column:1/-1' };
    openModal([h('h3', { text: it ? 'Ubah program / kegiatan' : 'Tambah program / kegiatan' }),
      h('div', { class: 'form-2' }, h('label', {}, 'Kode RO', f.kode_ro), h('label', {}, 'Penanggung jawab', unit), h('label', full, 'Rincian output', f.ro), h('label', full, 'Program', f.program),
        h('label', full, 'Uraian kegiatan', f.kegiatan), h('label', {}, 'Target', f.target), h('label', {}, 'Satuan', f.satuan), h('label', full, 'Pagu (Rp)', f.pagu),
        h('label', {}, 'Bobot kompleksitas', bob), h('label', {}, 'Jumlah kegiatan', f.jml_kegiatan), h('label', {}, 'Estimasi jam kerja / tahun', f.jam_kerja), h('label', {}, 'Catatan', f.catatan),
        x.pj_file ? h('div', { class: 'hint', style: 'grid-column:1/-1', text: 'PJ di file sumber: ' + x.pj_file + (x.tim_file ? ' · ' + x.tim_file : '') }) : null,
        h('h4', { style: 'grid-column:1/-1;margin-bottom:0', text: 'Rincian jam kerja (ABK) — norma waktu × volume' }),
        h('div', { class: 'row', style: 'grid-column:1/-1;gap:8px' }, jenisSel, h('button', { type: 'button', class: 'btn ghost sm', text: 'Isi dari templat', onclick: applyTpl }), h('button', { type: 'button', class: 'btn ghost sm', text: '+ Tahapan', onclick: function () { rows.push(['', 0, 1, 'kegiatan']); drawR(); } }),
          h('button', { type: 'button', class: 'btn ghost sm', text: 'Kosongkan', onclick: function () { rows = []; drawR(); } })),
        h('div', { class: 'tbl-wrap', style: 'grid-column:1/-1;max-height:300px' }, rTbl), h('div', { style: 'grid-column:1/-1' }, rTot)), err,
      h('div', { class: 'row end' }, h('button', { class: 'btn ghost', text: 'Batal', onclick: closeModal }), h('button', { class: 'btn primary', text: 'Simpan', onclick: function () {
        var d = { id: x.id || '', tim_file: x.tim_file || '', pj_file: x.pj_file || '', bobot: bob.value };
        Object.keys(f).forEach(function (k) { d[k] = f[k].value; });
        d.rincian_jam = rows.length ? JSON.stringify({ j: jenisSel.value, t: rows.map(function (r) { var o = [String(r[0]), bkNum(r[1]), bkNum(r[2]), String(r[3] || '')]; if (r[4]) o.push(r[4]); return o; }), c: rinc && rinc.c || '' }) : '';
        var uk = unit.value.split('|'); d.unit_tim = unit.value ? uk[0] : ''; d.unit_sub = unit.value ? uk.slice(1).join('|') : '';
        loading(true);
        withToken('apiSaveBebanItem', d).then(function () { closeModal(); toast('Kegiatan tersimpan.'); loadBeban(); }).catch(function (e) { msg(err, e.message, 'err'); }).finally(function () { loading(false); });
      } }))]);
    $('modalCard').classList.add('wide');
  }
  $('btnBkAdd').addEventListener('click', function () { if (S.bk) bkForm(null); });
  $('btnBkSet').addEventListener('click', function () {
    var m = S.bk.meta, inp = function (k, o) { return h('input', Object.assign({ value: m[k] || '' }, o || {})); };
    var f = { dasar: inp('dasar', { maxlength: 300 }), tahun: inp('tahun', { maxlength: 4, inputmode: 'numeric' }), w_pagu: inp('w_pagu', { type: 'number', min: 0, max: 100 }), w_keg: inp('w_keg', { type: 'number', min: 0, max: 100 }),
      jam_efektif: inp('jam_efektif', { type: 'number', min: 100, max: 3000 }), jam_hari: inp('jam_hari', { type: 'number', step: '0.5', min: 1, max: 12 }), allowance: inp('allowance', { type: 'number', min: 0, max: 60 }),
      cuti_lain: inp('cuti_lain', { type: 'number', min: 0, max: 60 }), batas_tinggi: inp('batas_tinggi', { type: 'number', step: '0.05', min: 1, max: 5 }), batas_rendah: inp('batas_rendah', { type: 'number', step: '0.05', min: 0, max: 1 }) };
    var jm = h('select', {}, h('option', { value: 'kalender', text: 'Dihitung dari kalender (libur nasional & cuti bersama)' }), h('option', { value: 'manual', text: 'Manual (isi jam efektif / tahun)' })); jm.value = m.jam_mode || 'kalender';
    var tk = h('select', {}, Object.keys(BK_KALENDER).map(function (y) { return h('option', { value: y, text: y }); })); tk.value = BK_KALENDER[m.tahun_kal] ? m.tahun_kal : Object.keys(BK_KALENDER)[0];
    var prevJam = h('div', { class: 'msg', style: 'grid-column:1/-1' });
    var upd = function () {
      var mm = { jam_mode: jm.value, tahun_kal: tk.value, jam_hari: f.jam_hari.value, allowance: f.allowance.value, cuti_lain: f.cuti_lain.value, jam_efektif: f.jam_efektif.value }, r = bkJamEf(mm);
      prevJam.textContent = r.kal ? 'Hasil: ' + r.kal.hariKerja + ' hari kerja × ' + fmt(r.kal.jamHari, 1) + ' jam × ' + (100 - r.kal.allowance) + '% = ' + fmt(r.jam) + ' jam kerja efektif/tahun' : 'Hasil: ' + fmt(r.jam) + ' jam kerja efektif/tahun (manual)';
      f.jam_efektif.disabled = jm.value !== 'manual'; tk.disabled = f.jam_hari.disabled = f.allowance.disabled = f.cuti_lain.disabled = jm.value === 'manual';
    };
    [jm, tk, f.jam_hari, f.allowance, f.cuti_lain, f.jam_efektif].forEach(function (el) { el.addEventListener('input', upd); el.addEventListener('change', upd); });
    var err = h('div', { class: 'msg err hidden' }), full = { style: 'grid-column:1/-1' };
    setTimeout(upd, 0);
    openModal([h('h3', { text: 'Pengaturan analisis beban kerja' }), h('div', { class: 'form-2' }, h('label', full, 'Dasar / sumber data', f.dasar), h('label', {}, 'Tahun anggaran', f.tahun), h('span'),
      h('label', {}, 'Bobot anggaran (%)', f.w_pagu), h('label', {}, 'Bobot kegiatan (%)', f.w_keg),
      h('label', {}, 'Dasar jam kerja efektif', jm), h('label', {}, 'Tahun kalender libur', tk),
      h('label', {}, 'Jam kerja per hari', f.jam_hari), h('label', {}, 'Waktu luang / allowance (%)', f.allowance),
      h('label', {}, 'Pengurang hari lain (mis. cuti tahunan)', f.cuti_lain), h('label', {}, 'Jam efektif manual / tahun', f.jam_efektif), prevJam,
      h('label', {}, 'Batas indeks beban tinggi', f.batas_tinggi), h('label', {}, 'Batas indeks beban rendah', f.batas_rendah)),
      h('p', { class: 'hint', text: 'Jam kerja efektif = hari kerja (Senin–Jumat dikurangi libur nasional dan cuti bersama) × jam kerja per hari × (100% − waktu luang). Pedoman ABK: waktu luang 30%, jam kerja 7,5 jam/hari. Bobot anggaran dan kegiatan dinormalkan otomatis.' }), err,
      h('div', { class: 'row end' }, h('button', { class: 'btn ghost', text: 'Batal', onclick: closeModal }), h('button', { class: 'btn primary', text: 'Simpan', onclick: function () {
        var d = {}; Object.keys(f).forEach(function (k) { d[k] = f[k].value; }); d.jam_mode = jm.value; d.tahun_kal = tk.value;
        loading(true); withToken('apiSaveBebanMeta', d).then(function () { closeModal(); toast('Pengaturan tersimpan.'); loadBeban(); }).catch(function (e) { msg(err, e.message, 'err'); }).finally(function () { loading(false); });
      } }))]);
    $('modalCard').classList.add('wide');
  });
  /** Impor file sebaran program: kolom Kode RO, Rincian Output, Target, Satuan, Pagu Anggaran, Tim Kerja, Penanggungjawab Program, Program, Program / Kegiatan. */
  $('btnBkImport').addEventListener('click', function () {
    var file = h('input', { type: 'file', accept: '.xlsx,.xls' }), prev = h('div'), err = h('div', { class: 'msg err hidden' });
    var dasar = h('input', { maxlength: 300, value: S.bk.meta.dasar || '' }), tahun = h('input', { maxlength: 4, value: S.bk.meta.tahun || String(new Date().getFullYear() + 1) });
    var parsed = null, btn = h('button', { class: 'btn primary', text: 'Simpan & ganti data', disabled: true });
    file.addEventListener('change', function () {
      var fl = file.files[0]; if (!fl) return;
      if (!dasar.value) dasar.value = fl.name.replace(/\.xlsx?$/i, '').replace(/_/g, ' ');
      loading(true);
      ensureXlsx().then(function () { return fl.arrayBuffer(); }).then(function (buf) {
        var wb = XLSX.read(buf, { type: 'array' }), rows = null, ws = null;
        wb.SheetNames.some(function (n) { var a = XLSX.utils.sheet_to_json(wb.Sheets[n], { header: 1, defval: '' }); if (a.some(function (r) { return r.some(function (c) { return /kode\s*ro/i.test(String(c)); }); })) { rows = a; ws = n; return true; } return false; });
        if (!rows) throw new Error('Kolom "Kode RO" tidak ditemukan pada file.');
        var hi = rows.findIndex(function (r) { return r.some(function (c) { return /kode\s*ro/i.test(String(c)); }); }), hd = rows[hi].map(function (c) { return String(c).trim().toLowerCase(); });
        var col = function (re, not) { return hd.findIndex(function (c) { return re.test(c) && !(not && not.test(c)); }); };
        var C = { kode: col(/kode\s*ro/), ro: col(/rincian\s*output/), target: col(/target/), satuan: col(/satuan/), pagu: col(/pagu/), tim: col(/^tim/), pj: col(/penanggung|pengampu|pj/),
          program: col(/^program\s*$/), kegiatan: col(/program\s*\/\s*kegiatan|kegiatan/) };
        if (C.kode < 0 || C.pj < 0 || C.pagu < 0) throw new Error('Kolom wajib: Kode RO, Pagu Anggaran, Penanggungjawab.');
        var U = bkUnits().list, out = [];
        rows.slice(hi + 1).forEach(function (r) {
          var v = function (k) { return C[k] >= 0 ? String(r[C[k]] == null ? '' : r[C[k]]).trim() : ''; };
          if (!v('kode') || !v('pj')) return;
          var keg = v('kegiatan'), u = bkMatch(U, v('pj'), v('tim'));
          out.push({ kode_ro: v('kode'), ro: v('ro'), target: v('target'), satuan: v('satuan'), pagu: String(Number(String(r[C.pagu]).replace(/[^\d.-]/g, '')) || 0),
            tim_file: v('tim'), pj_file: v('pj'), program: v('program'), kegiatan: keg, unit_tim: u ? u.tim : '', unit_sub: u ? u.sub : '', _unit: u ? u.key : '',
            bobot: String(bkAutoBobot(keg)), jml_kegiatan: String(bkCountKeg(keg)), jam_kerja: '', catatan: '' });
        });
        if (!out.length) throw new Error('Tidak ada baris dengan Kode RO dan penanggung jawab.');
        parsed = out; btn.disabled = false;
        var tot = out.reduce(function (a, o) { return a + Number(o.pagu); }, 0);
        append(clear(prev), [h('p', { class: 'hint', text: 'Lembar "' + ws + '": ' + out.length + ' baris · pagu ' + bkRp(tot) + '. Periksa pemetaan penanggung jawab; bobot dan jumlah kegiatan diisi otomatis dan dapat diubah setelah disimpan.' }),
          h('div', { class: 'tbl-wrap', style: 'max-height:46vh' }, h('table', { class: 'tbl' }, h('thead', {}, h('tr', {}, ['Kode RO', 'Program', 'Pagu', 'PJ di file', 'Dipetakan ke', 'Bobot', 'Kegiatan'].map(function (c) { return h('th', { text: c }); }))),
            h('tbody', {}, out.map(function (o) {
              var sel = h('select', { style: 'max-width:260px' }); bkUnitOptions(sel, o._unit, false);
              sel.addEventListener('change', function () { var k = sel.value.split('|'); o._unit = sel.value; o.unit_tim = sel.value ? k[0] : ''; o.unit_sub = sel.value ? k.slice(1).join('|') : ''; });
              return h('tr', {}, h('td', { class: 'nw', text: o.kode_ro }), h('td', { class: 'wraptxt', text: o.program || o.ro }), h('td', { class: 'num nw', text: bkRp(Number(o.pagu)) }),
                h('td', { class: 'wraptxt', text: o.pj_file }), h('td', {}, sel), h('td', { class: 'num', text: o.bobot }), h('td', { class: 'num', text: o.jml_kegiatan }));
            }))))]);
      }).catch(function (e) { parsed = null; btn.disabled = true; msg(err, e.message, 'err'); }).finally(function () { loading(false); });
    });
    btn.addEventListener('click', function () {
      if (!parsed) return;
      loading(true);
      withToken('apiReplaceBebanKerja', parsed.map(function (o) { var c = Object.assign({}, o); delete c._unit; return c; }), { dasar: dasar.value, tahun: tahun.value })
        .then(function (r) { closeModal(); toast(r.jumlah + ' kegiatan diimpor. Data sebelumnya diarsipkan.'); loadBeban(); }).catch(function (e) { msg(err, e.message, 'err'); }).finally(function () { loading(false); });
    });
    openModal([h('h3', { text: 'Impor sebaran program dan pengampu substansi' }),
      h('p', { class: 'hint', text: 'Format: kolom Kode RO, Rincian Output, Target, Satuan, Pagu Anggaran, Tim Kerja, Penanggungjawab Program, Program, Program / Kegiatan. Data lama diganti dan diarsipkan. File diproses di peramban; hanya isi tabel yang dikirim ke basis data privat.' }),
      h('div', { class: 'form-2' }, h('label', { style: 'grid-column:1/-1' }, 'File Excel', file), h('label', {}, 'Dasar / sumber data', dasar), h('label', {}, 'Tahun anggaran', tahun)), prev, err,
      h('div', { class: 'row end' }, h('button', { class: 'btn ghost', text: 'Batal', onclick: closeModal }), btn)]);
    $('modalCard').classList.add('wide', 'xwide');
  });
  function bkSummaryAoa(A) {
    var head = ['Tim kerja', 'Penanggung jawab substansi', 'Nama PJ', 'Anggota', 'Pegawai efektif', 'PNS', 'PPPK', 'Alih daya', 'Jumlah RO', 'Jumlah kegiatan', 'Skor kegiatan', 'Pagu (Rp)', 'Pagu per pegawai (Rp)', 'Skor per pegawai', 'Indeks beban', 'Status', 'Σ jam kerja', 'Kebutuhan pegawai (ABK)'];
    return [head].concat(A.units.map(function (u) {
      return [u.tim, u.nama, u.pjNama, u.n, u.ef, u.pns, u.pppk, u.ad, u.nRO, u.nKeg, u.skor, u.pagu, Math.round(u.paguPP), Math.round(u.skorPP * 10) / 10,
        u.tu || u.indeks == null ? '' : Math.round(u.indeks * 100) / 100, u.tu ? 'Dukungan manajemen' : u.status, u.jam || '', u.kebutuhan == null ? '' : Math.round(u.kebutuhan * 10) / 10];
    }));
  }
  $('btnBkXlsx').addEventListener('click', function () {
    if (!S.bk || !S.bk.items.length) return toast('Belum ada data beban kerja.');
    var A = S.bkA; loading(true);
    withToken('apiLogReport', 'xlsx', { names: true, filter: 'Analisis beban kerja · ' + S.bk.items.length + ' kegiatan' }).then(ensureXlsx).then(function () {
      var wb = XLSX.utils.book_new(), um = {}; A.units.forEach(function (u) { um[u.key] = u; });
      var ws1 = XLSX.utils.aoa_to_sheet(bkSummaryAoa(A)); ws1['!cols'] = [{ wch: 26 }, { wch: 46 }, { wch: 30 }].concat(new Array(15).fill({ wch: 13 }));
      XLSX.utils.book_append_sheet(wb, ws1, 'Ringkasan per PJ');
      var aoa = [['Kode RO', 'Rincian Output', 'Target', 'Satuan', 'Pagu Anggaran', 'Tim Kerja', 'Penanggungjawab Program', 'Program', 'Program / Kegiatan', 'Bobot', 'Jumlah kegiatan', 'Jam kerja/tahun', 'Catatan']].concat(S.bk.items.map(function (it) {
        var u = um[it._unit];
        return [it.kode_ro, it.ro, bkNum(it.target) || '', it.satuan, bkNum(it.pagu), u ? u.tim : it.tim_file, u ? u.nama : it.pj_file, it.program, it.kegiatan, bkNum(it.bobot), bkNum(it.jml_kegiatan), it.jam_kerja ? bkNum(it.jam_kerja) : '', it.catatan];
      }));
      var ws2 = XLSX.utils.aoa_to_sheet(aoa); ws2['!cols'] = [{ wch: 10 }, { wch: 40 }, { wch: 8 }, { wch: 10 }, { wch: 16 }, { wch: 22 }, { wch: 40 }, { wch: 40 }, { wch: 60 }, { wch: 7 }, { wch: 9 }, { wch: 10 }, { wch: 20 }];
      XLSX.utils.book_append_sheet(wb, ws2, 'Program dan Kegiatan');
      var ra = [['Kode RO', 'Program', 'Penanggung jawab', 'Jenis', 'Tahapan', 'Norma waktu (jam)', 'Volume', 'Satuan', 'Jam kerja']];
      S.bk.items.forEach(function (it) { var u = um[it._unit], r = null; try { r = JSON.parse(it.rincian_jam || 'null'); } catch (e) { r = null; }
        if (r) r.t.forEach(function (x) { ra.push([it.kode_ro, it.program || it.ro, u ? u.nama : it.pj_file, (BK_JENIS[r.j] || BK_JENIS.manual).label, x[0], x[1], x[2], x[3], Math.round(x[1] * x[2] * 100) / 100]); });
        else if (it.jam_kerja) ra.push([it.kode_ro, it.program || it.ro, u ? u.nama : it.pj_file, 'Manual', '(tanpa rincian)', '', '', '', bkNum(it.jam_kerja)]); });
      if (ra.length > 1) { var ws4 = XLSX.utils.aoa_to_sheet(ra); ws4['!cols'] = [{ wch: 10 }, { wch: 40 }, { wch: 36 }, { wch: 26 }, { wch: 50 }, { wch: 10 }, { wch: 9 }, { wch: 14 }, { wch: 10 }]; XLSX.utils.book_append_sheet(wb, ws4, 'Rincian Jam Kerja ABK'); }
      var k = A.jamKal;
      if (k) {
        var ja = [['Perhitungan jam kerja efektif tahun ' + k.tahun], ['Dasar: ' + k.kal.dasar], [], ['Uraian', 'Nilai', 'Satuan'], ['Jumlah hari dalam setahun', k.hari, 'hari'], ['Sabtu dan Minggu', -k.weekend, 'hari'], ['Hari Senin–Jumat', k.senJum, 'hari'],
          ['Libur nasional pada hari kerja', -k.liburWD, 'hari'], ['Cuti bersama pada hari kerja', -k.cutiWD, 'hari'], ['Pengurang lain', -k.lain, 'hari'], ['Hari kerja efektif', k.hariKerja, 'hari'],
          ['Jam kerja per hari', k.jamHari, 'jam'], ['Jam kerja formal setahun', k.jamFormal, 'jam'], ['Waktu luang (allowance)', k.allowance, '%'], ['Jam kerja efektif setahun', k.jamEfektif, 'jam'], [],
          ['Tanggal', 'Hari', 'Jenis', 'Keterangan', 'Mengurangi hari kerja']];
        k.kal.libur.map(function (x) { return [x, 'Libur nasional']; }).concat(k.kal.cuti.map(function (x) { return [x, 'Cuti bersama']; })).sort(function (a, b) { return a[0][0] < b[0][0] ? -1 : 1; }).forEach(function (x) {
          var g = bkParseD(x[0][0]).getDay(); ja.push([x[0][0], BK_HARI[g], x[1], x[0][1], g === 0 || g === 6 ? 'Tidak (akhir pekan)' : 'Ya']);
        });
        var ws3 = XLSX.utils.aoa_to_sheet(ja); ws3['!cols'] = [{ wch: 34 }, { wch: 12 }, { wch: 16 }, { wch: 40 }, { wch: 20 }];
        XLSX.utils.book_append_sheet(wb, ws3, 'Jam Kerja Efektif ' + k.tahun);
      }
      XLSX.writeFile(wb, 'Analisis_Beban_Kerja_' + dateTag() + '.xlsx'); toast('Analisis beban kerja diunduh.');
    }).catch(function (e) { toast(e.message); }).finally(function () { loading(false); });
  });
  $('btnBkPdf').addEventListener('click', function () {
    if (!S.bk || !S.bk.items.length) return toast('Belum ada data beban kerja.');
    var A = S.bkA, by = (S.user && (S.user.nama || S.user.username)) || '', at = new Date().toLocaleString('id-ID', { dateStyle: 'long', timeStyle: 'short' });
    loading(true);
    withToken('apiLogReport', 'pdf', { names: true, filter: 'Analisis beban kerja' }).then(function () {
      var area = clear($('printArea')), aoa = bkSummaryAoa(A), keep = [1, 2, 4, 8, 9, 11, 12, 14, 15];
      var wrap = h('div', { class: 'rp rp-land rp-nom' }, h('div', { class: 'rp-head' },
        h('div', {}, h('div', { class: 'rp-title', text: 'Analisis Beban Kerja Penanggung Jawab Substansi' }), h('div', { class: 'rp-sub', text: (S.meta && S.meta.satker) || '' }),
          h('div', { class: 'rp-sub', text: (S.bk.meta.dasar || '') + (S.bk.meta.tahun ? ' · TA ' + S.bk.meta.tahun : '') + ' · bobot anggaran ' + A.wp + '% / kegiatan ' + A.wk + '%' })),
        h('div', { class: 'rp-meta' }, h('div', { class: 'rp-conf', text: 'RAHASIA' }), h('div', { text: 'Dicetak oleh ' + by }), h('div', { text: at }))));
      wrap.appendChild(h('table', {}, h('thead', {}, h('tr', {}, keep.map(function (i) { return h('th', { text: aoa[0][i] }); }))),
        h('tbody', {}, aoa.slice(1).map(function (r) { return h('tr', {}, keep.map(function (i) { var v = r[i]; return h('td', { class: typeof v === 'number' ? 'num' : '', text: typeof v === 'number' ? (i === 14 ? fmt(v, 2) : fmt(v)) : String(v) }); })); }))));
      var rk = $('bkRekom').cloneNode(true); if (!rk.childNodes.length) { bkRekom(A); rk = $('bkRekom').cloneNode(true); }
      rk.removeAttribute('id'); wrap.appendChild(h('h2', { text: 'Catatan dan rekomendasi' })); wrap.appendChild(rk);
      A.units.forEach(function (u) {
        if (!u.items.length) return;
        wrap.appendChild(h('h2', { text: u.nama + ' (' + u.tim + ')' }));
        wrap.appendChild(h('table', {}, h('thead', {}, h('tr', {}, ['Kode RO', 'Program', 'Target', 'Pagu (Rp)', 'Bobot × kegiatan'].map(function (c) { return h('th', { text: c }); }))),
          h('tbody', {}, u.items.map(function (it) { return h('tr', {}, h('td', { class: 'nw', text: it.kode_ro }), h('td', { text: it.program || it.ro }), h('td', { class: 'nw', text: it.target ? fmt(bkNum(it.target)) + ' ' + it.satuan : '' }), h('td', { class: 'num', text: fmt(bkNum(it.pagu)) }), h('td', { class: 'num', text: it.bobot + ' × ' + it.jml_kegiatan })); }))));
      });
      wrap.appendChild(h('div', { class: 'rp-foot', text: 'RAHASIA — dokumen internal. Dicetak oleh ' + by + ', ' + at + '.' }));
      area.appendChild(wrap);
      document.body.classList.add('printing');
      var done = function () { document.body.classList.remove('printing'); clear($('printArea')); window.removeEventListener('afterprint', done); };
      window.addEventListener('afterprint', done); setTimeout(function () { window.print(); }, 150);
    }).catch(function (e) { toast(e.message); }).finally(function () { loading(false); });
  });

  /* ===================== TIM KERJA ===================== */
  function timCount(list) {
    var c = { n: list.length, pns: 0, pppk: 0, ad: 0, lain: 0 };
    list.forEach(function (r) { if (r.status === 'PNS') c.pns++; else if (r.status === 'PPPK') c.pppk++; else if (r.status === 'Alih Daya') c.ad++; else c.lain++; });
    return c;
  }
  function timCountText(list) {
    var c = timCount(list), p = [];
    if (c.pns) p.push(c.pns + ' PNS'); if (c.pppk) p.push(c.pppk + ' PPPK'); if (c.ad) p.push(c.ad + ' Alih Daya'); if (c.lain) p.push(c.lain + ' lainnya');
    return c.n + ' pegawai' + (p.length ? ' = ' + p.join(' + ') : '');
  }
  function loadTim() {
    loading(true);
    withToken('apiGetTimKerja').then(function (d) {
      d.purnaRows = d.rows.filter(function (r) { return r.purna; }); d.rows = d.rows.filter(function (r) { return !r.purna; });
      S.tim = d; renderTim();
    })
      .catch(function (e) { toast(e.message); }).finally(function () { loading(false); });
  }
  var TIM_KEPALA_URUT = { 'Kepala Subdirektorat': 0, 'Kepala Subbagian': 0, 'Ketua Tim Kerja': 1 };
  function timGroups(rows, lowong) {
    var tims = [], tm = {};
    rows.forEach(function (r) {
      var t = tm[r.tim]; if (!t) { t = tm[r.tim] = { nama: r.tim, kepala: [], subs: [], sm: {}, rows: [] }; tims.push(t); }
      t.rows.push(r);
      if (!r.sub) { t.kepala.push(r); return; }
      var sb = t.sm[r.sub]; if (!sb) { sb = t.sm[r.sub] = { nama: r.sub, pj: [], rows: [], all: [] }; t.subs.push(sb); }
      sb.all.push(r); (r.peran === 'Penanggung Jawab' ? sb.pj : sb.rows).push(r);
    });
    // jabatan ketua/kepala yang masih lowong ditempatkan di bawah pimpinan tim
    (lowong || []).forEach(function (r) { var t = tm[r.tim]; if (t && !r.sub) t.kepala.push(r); });
    tims.forEach(function (t) {
      t.kepala = t.kepala.map(function (r, i) { return [r, i]; }).sort(function (a, b) {
        var ua = TIM_KEPALA_URUT[a[0].peran], ub = TIM_KEPALA_URUT[b[0].peran];
        return (ua == null ? 2 : ua) - (ub == null ? 2 : ub) || a[1] - b[1];
      }).map(function (x) { return x[0]; });
    });
    return tims;
  }
  /** Status tugas belajar mengikuti Daftar Nominatif (database utama); keterangan nota dinas hanya dipakai bila pegawai tidak ditemukan di nominatif. */
  var TUBEL_RE = /tubel|tugas\s*belajar/i;
  function timTubel(r) { return r.terdata ? /^Tugas Belajar/i.test(r.kedudukan || '') : TUBEL_RE.test(r.ket || ''); }
  function timTubelBeda(r) { return !!(r.terdata && TUBEL_RE.test(r.ket || '') && !timTubel(r)); }
  function timKetTxt(r) {
    var k = String(r.ket || '');
    if (r.terdata) k = k.replace(/(tubel|tugas\s*belajar)[^,;]*/ig, '').replace(/^[\s,;·-]+|[\s,;·-]+$/g, '');
    return [k, r.kedudukan].filter(Boolean).join(', ');
  }
  function renderTim() {
    var d = S.tim; if (!d) return;
    var m = d.meta || {};
    $('timDasar').textContent = m.nomor ? 'Dasar: Nota Dinas Direktur Nomor ' + m.nomor + (m.tanggal ? ' tanggal ' + m.tanggal : '') + (m.berlaku ? ' · berlaku mulai ' + m.berlaku : '') + (m.perihal ? ' · ' + m.perihal : '') : 'Dasar nota dinas belum diisi.';
    ['btnTimMeta', 'btnTimImport', 'btnTimAdd'].forEach(function (id) { show($(id), !!d.canEdit); });
    var all = d.rows, c = timCount(all), tims = timGroups(all);
    renderTimSync(d);
    var tbRows = all.filter(timTubel), tb = tbRows.length, tbBeda = all.filter(timTubelBeda).length;
    var tbKat = function (k) { return tbRows.filter(function (r) { return new RegExp(k, 'i').test(r.kedudukan || ''); }).length; };
    var tbSub = tb ? tbKat('\\(meninggalkan') + ' meninggalkan · ' + tbKat('tidak meninggalkan') + ' tidak meninggalkan tugas' : 'sesuai Daftar Nominatif';
    if (tb && tb - tbKat('meninggalkan') > 0) tbSub += ' · ' + (tb - tbKat('meninggalkan')) + ' kategori belum diisi';
    if (tbBeda) tbSub += ' · ' + tbBeda + ' catatan tubel di nota dinas belum tercatat di nominatif';
    var kp = clear($('timKpis'));
    var tile = function (l, v, sub) { return h('div', { class: 'kpi' }, h('div', { class: 'k-label', text: l }), h('div', { class: 'k-val', text: v }), h('div', { class: 'k-sub', text: sub || '' })); };
    append(kp, [tile('Jumlah pegawai', fmt(c.n), tims.length + ' tim kerja / subbagian'), tile('PNS', fmt(c.pns), 'termasuk ketua & PJ'), tile('PPPK', fmt(c.pppk), ''),
      tile('Alih daya', fmt(c.ad), ''), (function () {
        var t = tile('Tugas belajar', fmt(tb), tbSub + ' · sumber: Daftar Nominatif');
        if (S.user && /ADMIN|PENGELOLA/.test(S.user.role || '')) { t.classList.add('clickable'); t.title = 'Buka Daftar Nominatif (filter tugas belajar)'; t.addEventListener('click', function () { S.nomPreset = { nomKed: 'Tugas Belajar' }; openTab('nominatif'); }); }
        return t;
      })()]);
    var sel = $('timFilter'), cur = sel.value; clear(sel);
    sel.appendChild(h('option', { value: '', text: 'Semua tim kerja' }));
    tims.forEach(function (t) { sel.appendChild(h('option', { value: t.nama, text: t.nama })); });
    sel.appendChild(h('option', { value: '__cek', text: '⚠ Perlu dicek (NIP tidak valid / tidak ada di data pegawai)' }));
    sel.value = cur || '';
    renderTimList();
    renderTimCharts();
    if (!$('timBagan').classList.contains('hidden')) renderTimBagan();
  }

  /* ---------- Bagan hierarki tim kerja (SVG) ---------- */
  function renderTimBagan() {
    var d = S.tim, wrap = clear($('timBaganWrap')); if (!d || !d.rows.length) return;
    var tims = timGroups(d.rows, d.lowong), F = 'Inter, Arial, sans-serif';
    var COLW = 330, GAP = 22, PAD = 24, n = tims.length, W = PAD * 2 + n * COLW + (n - 1) * GAP;
    var ROW = 30, STC = { 'PNS': '#0069F6', 'PPPK': '#E8730C', 'Alih Daya': '#7A5AF8' };
    var svg = sv('svg', { xmlns: SVGNS, 'font-family': F, role: 'img', 'aria-label': 'Bagan hierarki tim kerja' });
    var bg = sv('rect', { x: 0, y: 0, width: W, height: 100, fill: '#ffffff' }); svg.appendChild(bg);
    var g = sv('g'); svg.appendChild(g);
    var T = function (x, y, txt, o) { o = o || {}; g.appendChild(sv('text', { x: x, y: y, 'font-size': o.size || 11, 'font-weight': o.bold ? 700 : 400, fill: o.fill || '#0F0F0F', 'text-anchor': o.anchor || 'start' }, txt)); };
    var cut = function (t, nmax) { t = String(t || ''); return t.length > nmax ? t.slice(0, nmax - 1) + '…' : t; };
    var line = function (x1, y1, x2, y2, c) { g.appendChild(sv('line', { x1: x1, y1: y1, x2: x2, y2: y2, stroke: c || '#0F0F0F', 'stroke-width': 1.5 })); };
    var m = d.meta || {};
    T(PAD, 32, 'SUSUNAN TIM KERJA DIREKTORAT PEMBELAJARAN DAN KEMAHASISWAAN', { size: 17, bold: true });
    T(PAD, 52, (m.nomor ? 'Nota Dinas ' + m.nomor + (m.tanggal ? ', ' + m.tanggal : '') + ' · ' : '') + 'Nama, jabatan, dan golongan sesuai data nominatif · ' + timCountText(d.rows), { size: 11, fill: '#5c5c5c' });
    // legenda
    var lx = W - PAD - 270;
    [['PNS', '#0069F6'], ['PPPK', '#E8730C'], ['Alih Daya', '#7A5AF8']].forEach(function (l, i) {
      g.appendChild(sv('circle', { cx: lx + i * 90, cy: 28, r: 5, fill: l[1] })); T(lx + i * 90 + 10, 32, l[0], { size: 11, bold: true });
    });
    // Direktur
    var pim = (d.pimpinan || [])[0], dw = 460, dh = 48, dx = (W - dw) / 2, dy = 74;
    g.appendChild(sv('rect', { x: dx, y: dy, width: dw, height: dh, rx: 10, fill: '#0F0F0F' }));
    T(W / 2, dy + 20, 'DIREKTUR PEMBELAJARAN DAN KEMAHASISWAAN', { anchor: 'middle', size: 12, bold: true, fill: '#ffffff' });
    T(W / 2, dy + 37, pim ? cut(pim.nama, 60) : '—', { anchor: 'middle', size: 11.5, bold: true, fill: '#F9DA00' });
    // garis ke tim
    var busY = dy + dh + 22, colX = function (i) { return PAD + i * (COLW + GAP); };
    line(W / 2, dy + dh, W / 2, busY);
    line(colX(0) + COLW / 2, busY, colX(n - 1) + COLW / 2, busY);
    var maxY = 0;
    // pejabat administrator (Kepala Subdirektorat) berada satu tingkat di atas tim kerja & ketua tim
    var isAtas = function (k) { return k.peran === 'Kepala Subdirektorat'; };
    var BAND = tims.some(function (t) { return t.kepala.some(isAtas); }) ? 70 : 0;
    tims.forEach(function (t, i) {
      var x = colX(i), y = busY + 18, cx = x + COLW / 2;
      var atas = t.kepala.filter(isAtas);
      if (atas.length) {
        line(cx, busY, cx, y);
        atas.forEach(function (k) {
          var bw = COLW - 20, bx = x + 10;
          g.appendChild(sv('rect', { x: bx, y: y, width: bw, height: 50, rx: 9, fill: '#0F0F0F' }));
          T(cx, y + 15, k.peran.toUpperCase() + ' ' + t.nama.replace(/^(Tim Kerja|Subbagian)\s+/i, '').toUpperCase(), { anchor: 'middle', size: 9.5, bold: true, fill: '#ffffff' });
          T(cx, y + 30, k.lowong ? 'Belum ditetapkan' : cut(k.nama, 44), { anchor: 'middle', size: 11.5, bold: true, fill: '#F9DA00' });
          T(cx, y + 43, cut(k.lowong ? (k.jabatan || 'Jabatan lowong') : [k.jabatan, k.gol].filter(Boolean).join(' · '), 56), { anchor: 'middle', size: 9, fill: '#d0d0d0' });
        });
        line(cx, y + 50, cx, y + BAND); y += BAND;
      } else { line(cx, busY, cx, y + BAND); y += BAND; }
      // kepala tim
      g.appendChild(sv('rect', { x: x, y: y, width: COLW, height: 46, rx: 9, fill: '#0F0F0F' }));
      T(cx, y + 19, cut(t.nama.toUpperCase(), 40), { anchor: 'middle', size: 11.5, bold: true, fill: '#ffffff' });
      T(cx, y + 35, timCountText(t.rows), { anchor: 'middle', size: 10, fill: '#F9DA00' });
      y += 46;
      t.kepala.filter(function (k) { return !isAtas(k); }).forEach(function (k) {
        line(cx, y, cx, y + 10); y += 10;
        var rc = { x: x + 14, y: y, width: COLW - 28, height: 46, rx: 8, fill: k.lowong ? '#FFFBEF' : '#FFF1C7', stroke: k.lowong ? '#C9B87A' : '#E6D9A8' };
        if (k.lowong) rc['stroke-dasharray'] = '5 4';
        g.appendChild(sv('rect', rc));
        T(cx, y + 14, (k.peran + (k.lowong ? ' ' + t.nama.replace(/^(Tim Kerja|Subbagian)\s+/i, '') : '')).toUpperCase(), { anchor: 'middle', size: 9, bold: true, fill: '#0069F6' });
        T(cx, y + 28, k.lowong ? 'Belum ditetapkan' : cut(k.nama, 44), { anchor: 'middle', size: 11, bold: !k.lowong, fill: k.lowong ? '#8a8a8a' : '#0F0F0F' });
        T(cx, y + 40, cut(k.lowong ? (k.jabatan || 'Jabatan lowong') : [k.jabatan, k.gol].filter(Boolean).join(' · '), 56), { anchor: 'middle', size: 9.5, fill: '#5c5c5c' });
        y += 46;
      });
      var spineX = x + 10, spineTop = y, lastMid = y;
      t.subs.forEach(function (sb) {
        y += 14;
        var top = y;
        // judul sub-tim
        g.appendChild(sv('rect', { x: x + 22, y: y, width: COLW - 22, height: 22, rx: 6, fill: '#0069F6' }));
        T(x + 30, y + 15, cut(sb.nama, 44), { size: 10.5, bold: true, fill: '#ffffff' });
        T(x + COLW - 8, y + 15, String(sb.all.length), { size: 10.5, bold: true, fill: '#F9DA00', anchor: 'end' });
        line(spineX, top + 11, x + 22, top + 11, '#0069F6'); lastMid = top + 11;
        y += 22;
        var members = sb.pj.concat(sb.rows);
        g.appendChild(sv('rect', { x: x + 22, y: y, width: COLW - 22, height: members.length * ROW + 6, fill: '#FFFDF5', stroke: '#F0E5BF' }));
        y += 3;
        members.forEach(function (r, j) {
          var yy = y + j * ROW, isPj = r.peran === 'Penanggung Jawab';
          if (isPj) g.appendChild(sv('rect', { x: x + 23, y: yy, width: COLW - 24, height: ROW, fill: '#FFF1C7' }));
          g.appendChild(sv('circle', { cx: x + 34, cy: yy + 11, r: 4.5, fill: STC[r.status] || '#9aa0a6' }));
          var tag = isPj ? 'PJ · ' : '';
          T(x + 44, yy + 14, cut(tag + r.nama, 40), { size: 10.5, bold: isPj });
          var extra = timKetTxt(r);
          T(x + 44, yy + 26, cut([r.jabatan, r.gol].filter(Boolean).join(' · ') + (extra ? ' · ' + extra : ''), 54), { size: 9, fill: extra ? '#a85b00' : '#5c5c5c' });
        });
        y += members.length * ROW + 3;
      });
      if (t.subs.length) { line(cx, spineTop, cx, spineTop + 6, '#0069F6'); line(spineX, spineTop + 6, cx, spineTop + 6, '#0069F6'); line(spineX, spineTop + 6, spineX, lastMid, '#0069F6'); }
      maxY = Math.max(maxY, y);
    });
    var H = maxY + 40;
    T(PAD, H - 14, 'INTERNAL — hanya untuk pengguna aplikasi kepegawaian. Dicetak ' + new Date().toLocaleDateString('id-ID', { dateStyle: 'long' }) + '.', { size: 9.5, fill: '#8a8a8a' });
    svg.setAttribute('viewBox', '0 0 ' + W + ' ' + H); svg.setAttribute('width', W); svg.setAttribute('height', H);
    bg.setAttribute('height', H);
    wrap.appendChild(svg); S.timSvg = svg;
  }
  function svgDownload(svgEl, base, fmtType) {
    if (!svgEl) return;
    var txt = new XMLSerializer().serializeToString(svgEl);
    if (fmtType === 'svg') { downloadBlob(new Blob([txt], { type: 'image/svg+xml' }), base + '_' + dateTag() + '.svg'); return; }
    var w = Number(svgEl.getAttribute('width')), hh = Number(svgEl.getAttribute('height')), scale = 2, img = new Image();
    img.onload = function () {
      var cv = document.createElement('canvas'); cv.width = w * scale; cv.height = hh * scale;
      var ctx = cv.getContext('2d'); ctx.fillStyle = '#fff'; ctx.fillRect(0, 0, cv.width, cv.height); ctx.drawImage(img, 0, 0, cv.width, cv.height);
      cv.toBlob(function (b) { downloadBlob(b, base + '_' + dateTag() + '.png'); toast('Gambar bagan diunduh.'); }, 'image/png');
    };
    img.onerror = function () { toast('Gagal membuat gambar. Coba unduh SVG.'); };
    img.src = 'data:image/svg+xml;charset=utf-8,' + encodeURIComponent(txt);
  }
  ['png', 'svg'].forEach(function (f) {
    $(f === 'png' ? 'btnTimBaganPng' : 'btnTimBaganSvg').addEventListener('click', function () {
      if (!S.timSvg) return;
      withToken('apiLogReport', f === 'png' ? 'png' : 'svg', { names: true, filter: 'Bagan tim kerja' }).catch(function () {});
      svgDownload(S.timSvg, 'Bagan_Tim_Kerja_Belmawa', f);
    });
  });

  /** Status sinkronisasi dengan data nominatif + daftar purna tugas & pegawai yang belum ditempatkan. */
  function renderTimSync(d) {
    var box = clear($('timSync')), cocok = d.rows.filter(function (r) { return r.terdata; }).length, viaNama = d.rows.filter(function (r) { return r.cocokVia === 'nama'; }).length;
    var tidak = d.rows.length - cocok;
    box.className = 'msg ' + (tidak || d.belum.length || d.purnaRows.length ? 'warn' : 'ok');
    append(box, [h('span', {}, h('b', { text: 'Sinkron dengan data nominatif: ' }), cocok + ' dari ' + d.rows.length + ' anggota cocok' + (viaNama ? ' (' + viaNama + ' dicocokkan lewat nama karena NIP di nota dinas berbeda/tidak ada)' : '') +
      '. Nama, jabatan, golongan, dan kelas mengikuti data nominatif' + (tidak ? '; ' + tidak + ' belum ditemukan di data nominatif' : '') +
      (d.purnaRows.length ? '; ' + d.purnaRows.length + ' sudah purna tugas (tidak dihitung)' : '') +
      (d.belum.length ? '; ' + d.belum.length + ' pegawai nominatif belum ditempatkan di tim kerja' : '') + '.'),
      tidak || d.belum.length || d.purnaRows.length ? h('button', { type: 'button', class: 'btn warn sm', text: 'Lihat rinciannya', onclick: function () {
        document.querySelector('#timSeg button[data-v=daftar]').click(); setTimeout(function () { var e = $('timExtra'); if (e) e.scrollIntoView({ behavior: 'smooth' }); }, 50);
      } }) : null]);
    // kartu rincian di tampilan daftar
    var ex = clear($('timExtra'));
    var showNip = !d.nipHidden;
    if (d.purnaRows.length) {
      ex.appendChild(h('div', { class: 'card' }, h('h3', { text: 'Sudah purna tugas (' + d.purnaRows.length + ')' }),
        h('div', { class: 'hint', style: 'margin-bottom:8px', text: 'Tercatat purna tugas di data pegawai, sehingga tidak dihitung pada tim kerja. Keluarkan dari susunan bila sudah tidak diperlukan.' }),
        h('div', { class: 'tbl-wrap' }, h('table', { class: 'tbl' }, h('thead', {}, h('tr', {}, ['Nama', showNip ? 'NIP' : null, 'Jabatan', 'Tim / sub-tim', 'TMT purna', d.canEdit ? '' : null].filter(function (x) { return x !== null; }).map(function (x) { return h('th', { text: x }); }))),
          h('tbody', {}, d.purnaRows.map(function (r) {
            return h('tr', {}, h('td', {}, h('b', { text: r.nama })), showNip ? h('td', { text: r.nip }) : null, h('td', { text: r.jabatan }), h('td', { text: r.tim + (r.sub ? ' › ' + r.sub : '') }),
              h('td', {}, h('span', { class: 'st kurang', text: r.tmt_purna || 'purna' })),
              d.canEdit ? h('td', {}, h('button', { class: 'btn ghost sm', text: 'Keluarkan dari tim', onclick: function () {
                confirmModal('Keluarkan ' + r.nama, [h('p', { text: r.nama + ' akan dikeluarkan dari ' + r.tim + (r.sub ? ' › ' + r.sub : '') + '.' })], 'Keluarkan', function () {
                  loading(true); withToken('apiDeleteTimAnggota', r.id).then(function () { toast(r.nama + ' dikeluarkan dari tim kerja.'); loadTim(); }).catch(function (e) { toast(e.message); }).finally(function () { loading(false); });
                }, true);
              } })) : null);
          }))))));
    }
    if (d.belum.length) {
      ex.appendChild(h('div', { class: 'card' }, h('h3', { text: 'Pegawai nominatif yang belum ditempatkan di tim kerja (' + d.belum.length + ')' }),
        h('div', { class: 'hint', style: 'margin-bottom:8px', text: 'Ada di data nominatif (aktif) tetapi tidak tercantum pada susunan tim kerja. Pimpinan tinggi tidak termasuk.' + (d.canEdit ? ' Gunakan "Tempatkan" untuk menambahkannya.' : '') }),
        h('div', { class: 'tbl-wrap' }, h('table', { class: 'tbl' }, h('thead', {}, h('tr', {}, ['Nama', showNip ? 'NIP' : null, 'Jabatan', 'Gol.', 'Status', 'Unit', d.canEdit ? '' : null].filter(function (x) { return x !== null; }).map(function (x) { return h('th', { text: x }); }))),
          h('tbody', {}, d.belum.map(function (r) {
            return h('tr', {}, h('td', {}, h('b', { text: r.nama }), r.kedudukan ? h('div', { class: 'unit-split', text: r.kedudukan }) : null), showNip ? h('td', { text: r.nip || '—' }) : null,
              h('td', { text: r.jabatan || '—' }), h('td', { text: r.gol || '—' }), h('td', { text: r.status }), h('td', { class: 'wraptxt', text: r.unit || '—' }),
              d.canEdit ? h('td', {}, h('button', { class: 'btn ghost sm', text: 'Tempatkan', onclick: function () { timForm(null, r); } })) : null);
          }))))));
    }
    if (d.rows.some(function (r) { return !r.terdata; })) {
      ex.appendChild(h('div', { class: 'hint', style: 'margin:-6px 0 14px', text: 'Anggota yang belum ditemukan di data nominatif ditandai "tidak ada di data pegawai" pada daftar; pilih filter "⚠ Perlu dicek" untuk melihatnya.' }));
    }
  }

  /* ---------- Grafik & rasio sebaran tim kerja ---------- */
  // Palet tervalidasi (kontras ≥ 3:1, aman buta warna) — urutan tetap: PNS, PPPK, Alih Daya
  var TIM_SERIES = [['pns', 'PNS', '#0069F6'], ['pppk', 'PPPK', '#E8730C'], ['ad', 'Alih Daya', '#7A5AF8']];
  var TIM_CHARTS = [];
  function pct(a, b) { return b ? (a / b * 100) : 0; }
  function pctTxt(v) { return (Math.round(v * 10) / 10).toString().replace('.', ',') + '%'; }
  function gcd(a, b) { return b ? gcd(b, a % b) : a; }
  function rasioTxt(arr) {
    var nz = arr.filter(function (x) { return x > 0; }); if (!nz.length) return '—';
    var g = nz.reduce(function (a, b) { return gcd(a, b); });
    return arr.map(function (x) { return x / g; }).join(' : ');
  }
  /** Label: jumlah total di ujung tumpukan + angka/persen di dalam segmen yang cukup lebar. */
  var TIM_LABELS = {
    id: 'timLabels',
    afterDatasetsDraw: function (chart, args, opt) {
      var ctx = chart.ctx; ctx.save(); ctx.textBaseline = 'middle';
      var n = chart.data.labels.length;
      for (var i = 0; i < n; i++) {
        var endX = 0, y = 0;
        chart.data.datasets.forEach(function (ds, di) {
          var el = chart.getDatasetMeta(di).data[i]; if (!el) return;
          var v = Number(ds.data[i]) || 0; y = el.y; endX = Math.max(endX, el.x);
          var w = Math.abs(el.x - el.base);
          var txt = opt.percent ? pctTxt(v) : String(v);
          ctx.font = '700 11px ' + FONT;
          if (v && w > ctx.measureText(txt).width + 8) { ctx.fillStyle = '#fff'; ctx.textAlign = 'center'; ctx.fillText(txt, (el.x + el.base) / 2, el.y); }
        });
        if (opt.totals) { ctx.font = '700 12px ' + FONT; ctx.fillStyle = COLORS.label; ctx.textAlign = 'left'; ctx.fillText(opt.totals[i], endX + 6, y); }
      }
      ctx.restore();
    }
  };
  function timLegend(id) {
    var lg = clear($(id));
    TIM_SERIES.forEach(function (sr) { lg.appendChild(h('span', {}, h('i', { style: 'background:' + sr[2] }), sr[1])); });
  }
  function stackedChart(boxId, labels, counts, opts) {
    var box = clear($(boxId));
    box.style.height = Math.max(170, labels.length * (opts.rowH || 44) + 60) + 'px';
    var cv = h('canvas', { role: 'img', 'aria-label': opts.aria }); box.appendChild(cv);
    var o = baseOpts(true);
    o.scales.x.stacked = true; o.scales.y.stacked = true; o.scales.x.grace = 0;
    if (opts.percent) { o.scales.x.max = 100; o.scales.x.ticks.callback = function (v) { return v + '%'; }; }
    o.layout = { padding: { right: opts.totals ? 92 : 12 } };
    o.scales.y.ticks.callback = function (v) { var l = String(labels[v]); return l.length > 46 ? l.slice(0, 45) + '…' : l; };
    o.plugins.tooltip.displayColors = true;
    o.plugins.tooltip.callbacks.title = function (it) { return labels[it[0].dataIndex]; };
    o.plugins.tooltip.callbacks.label = function (ctx) {
      var c = counts[ctx.dataIndex], raw = c[TIM_SERIES[ctx.datasetIndex][0]];
      return ctx.dataset.label + ': ' + raw + ' pegawai (' + pctTxt(pct(raw, c.n)) + ')';
    };
    var ch = new Chart(cv, { type: 'bar', options: o, plugins: [TIM_LABELS], data: { labels: labels, datasets: TIM_SERIES.map(function (sr) {
      return { label: sr[1], data: counts.map(function (c) { return opts.percent ? pct(c[sr[0]], c.n) : c[sr[0]]; }), backgroundColor: sr[2],
        borderColor: '#fff', borderWidth: { right: 2 }, borderSkipped: false, borderRadius: 0, maxBarThickness: 28, categoryPercentage: .78, barPercentage: .95 };
    }) } });
    ch.options.plugins.timLabels = { percent: !!opts.percent, totals: opts.totals || null };
    ch.update('none');
    TIM_CHARTS.push(ch);
  }
  function renderTimCharts() {
    var d = S.tim; if (!d) return;
    TIM_CHARTS.forEach(function (c) { try { c.destroy(); } catch (e) {} }); TIM_CHARTS = [];
    var all = d.rows, tims = timGroups(all), total = all.length;
    if (!total) { ['timChart1', 'timChart2', 'timChart3'].forEach(function (id) { clear($(id)); }); clear($('tblTimRasio')); return; }
    ['timLegend1', 'timLegend2', 'timLegend3'].forEach(timLegend);
    var labels = tims.map(function (t) { return t.nama; }), counts = tims.map(function (t) { return timCount(t.rows); });
    stackedChart('timChart1', labels, counts, { aria: 'Jumlah pegawai per tim kerja', totals: counts.map(function (c) { return c.n + ' (' + pctTxt(pct(c.n, total)) + ')'; }) });
    stackedChart('timChart2', labels, counts, { aria: 'Rasio status pegawai per tim', percent: true });
    // sub-tim
    var f3 = $('timChart3Filter'), cur = f3.value; clear(f3);
    f3.appendChild(h('option', { value: '', text: 'Semua tim kerja' })); tims.forEach(function (t) { f3.appendChild(h('option', { value: t.nama, text: t.nama })); });
    f3.value = cur || '';
    var subL = [], subC = [];
    tims.filter(function (t) { return !f3.value || t.nama === f3.value; }).forEach(function (t) {
      t.subs.forEach(function (sb) { subL.push((f3.value ? '' : t.nama.replace(/^Tim Kerja /, '').replace(/^Subbagian /, 'Subbag. ') + ' › ') + sb.nama.replace(/^PJ /, '')); subC.push(timCount(sb.all)); });
    });
    var nSub = subC.length, avg = nSub ? subC.reduce(function (a, c) { return a + c.n; }, 0) / nSub : 0;
    $('timChart3Sub').textContent = nSub + ' sub-tim · rata-rata ' + (Math.round(avg * 10) / 10).toString().replace('.', ',') + ' pegawai per sub-tim · angka di ujung = jumlah (porsi dalam timnya)';
    var timTotal = {}; tims.forEach(function (t) { timTotal[t.nama] = t.rows.length; });
    var subTimName = []; tims.filter(function (t) { return !f3.value || t.nama === f3.value; }).forEach(function (t) { t.subs.forEach(function () { subTimName.push(t.nama); }); });
    stackedChart('timChart3', subL, subC, { aria: 'Sebaran pegawai per sub-tim', rowH: 34, totals: subC.map(function (c, i) { return c.n + ' (' + pctTxt(pct(c.n, timTotal[subTimName[i]])) + ')'; }) });
    // tabel rasio
    var t = clear($('tblTimRasio'));
    var cols = ['Tim kerja', 'Jumlah', 'Porsi', 'PNS', 'PPPK', 'Alih daya', '% PNS', 'Rasio PNS : PPPK : alih daya', 'Sub-tim', 'Beban sub-tim', 'Tugas belajar'];
    append(t, h('thead', {}, h('tr', {}, cols.map(function (c, i) { return h('th', { class: i && i !== 7 ? 'num' : '', text: c }); }))));
    var tb = h('tbody');
    var rowOf = function (name, rows, subs, bold) {
      var c = timCount(rows), tub = rows.filter(timTubel).length;
      var beban = subs ? (Math.round(rows.filter(function (r) { return r.sub; }).length / Math.max(1, subs) * 10) / 10).toString().replace('.', ',') : '—';
      var cells = [name, c.n, pctTxt(pct(c.n, total)), c.pns, c.pppk, c.ad, pctTxt(pct(c.pns, c.n)), rasioTxt([c.pns, c.pppk, c.ad]), subs || '—', beban, tub];
      return h('tr', { class: bold ? 'tr-total' : '' }, cells.map(function (v, i) { return h('td', { class: i && i !== 7 ? 'num' : '' }, bold ? h('b', { text: String(v) }) : String(v)); }));
    };
    tims.forEach(function (tm) { tb.appendChild(rowOf(tm.nama, tm.rows, tm.subs.length)); });
    tb.appendChild(rowOf('Seluruh pegawai', all, tims.reduce(function (a, tm) { return a + tm.subs.length; }, 0), true));
    t.appendChild(tb);
  }
  $('timChart3Filter').addEventListener('change', renderTimCharts);
  document.querySelectorAll('#timSeg button').forEach(function (b) {
    b.addEventListener('click', function () {
      var v = b.getAttribute('data-v');
      document.querySelectorAll('#timSeg button').forEach(function (x) { x.classList.toggle('active', x === b); });
      show($('timGrafik'), v === 'grafik'); show($('timDaftar'), v === 'daftar'); show($('timBagan'), v === 'bagan');
      if (v === 'grafik') renderTimCharts();
      if (v === 'bagan') renderTimBagan();
    });
  });
  function renderTimList() {
    var d = S.tim; if (!d) return;
    var q = $('timCari').value.trim().toLowerCase(), f = $('timFilter').value;
    var cek = function (r) { return !r.nipValid || (r.status !== 'Alih Daya' && r.nip && !r.terdata); };
    var match = function (r) {
      if (f === '__cek' && !cek(r)) return false;
      if (f && f !== '__cek' && r.tim !== f) return false;
      return !q || (r.nama + ' ' + r.jabatan + ' ' + r.nip + ' ' + r.sub).toLowerCase().indexOf(q) >= 0;
    };
    var rows = d.rows.filter(match), box = clear($('timList'));
    $('timNote').textContent = rows.length + ' dari ' + d.rows.length + ' pegawai' + (d.masked ? ' · NIP disamarkan' : '') + (d.nipHidden ? ' · NIP tidak ditampilkan untuk peran PIMPINAN' : '');
    if (!d.rows.length) { box.appendChild(h('div', { class: 'card' }, h('div', { class: 'na', text: 'Belum ada data tim kerja.' + (d.canEdit ? ' Gunakan "Impor susunan baru" atau "+ Tambah anggota".' : '') }))); return; }
    var showNip = !d.nipHidden;
    var editBtn = function (r) { return d.canEdit ? h('button', { class: 'btn ghost sm', text: 'Ubah', onclick: function () { timForm(r); } }) : null; };
    var flag = function (r) {
      var out = [];
      if (r.nd && r.nd.nipBeda) out.push(h('span', { class: 'st lebih', title: 'NIP pada nota dinas berbeda; dipakai NIP dari data nominatif', text: 'NIP disesuaikan' }));
      var kt = timKetTxt(r); if (kt) out.push(h('span', { class: 'st lebih', title: r.terdata ? 'Kedudukan mengikuti Daftar Nominatif' : 'Keterangan nota dinas (pegawai tidak ditemukan di nominatif)', text: kt }));
      if (timTubelBeda(r)) out.push(h('span', { class: 'st muted', title: 'Nota dinas mencatat tugas belajar, tetapi di Daftar Nominatif kedudukannya sudah tidak tugas belajar. Yang dipakai: Daftar Nominatif.', text: 'Nota dinas: ' + r.ket + ' · nominatif: bukan tubel' + (S.user && /ADMIN|PENGELOLA/.test(S.user.role || '') ? ' — buka ›' : ''),
        onclick: S.user && /ADMIN|PENGELOLA/.test(S.user.role || '') ? function () { S.nomPreset = { cari: r.nama }; openTab('nominatif'); } : null, style: 'cursor:pointer' }));
      if (!r.nipValid) out.push(h('span', { class: 'st kurang', text: 'NIP tidak 18 digit' }));
      else if (r.status !== 'Alih Daya' && r.nip && !r.terdata) out.push(h('span', { class: 'st kurang', title: 'NIP tidak ditemukan pada data pegawai yang diimpor', text: 'tidak ada di data pegawai' }));
      return out;
    };
    var head = function (r, label) {
      if (r.lowong) return h('div', { class: 'tim-head' }, h('div', {}, h('div', { class: 'tim-role', text: label || r.peran }), h('b', { class: 'muted', text: 'Belum ditetapkan' }),
        h('div', { class: 'unit-split', text: r.jabatan || 'Jabatan lowong' }), h('div', {}, h('span', { class: 'st kurang', text: 'lowong' }))), editBtn(r));
      return h('div', { class: 'tim-head' }, h('div', {}, h('div', { class: 'tim-role', text: label || r.peran }), h('b', { text: r.nama }), ndNote(r),
        h('div', { class: 'unit-split', text: [r.jabatan, showNip ? r.nip : '', r.gol].filter(Boolean).join(' · ') }), h('div', {}, flag(r))), editBtn(r));
    };
    timGroups(rows, !q && !f ? d.lowong : []).forEach(function (t) {
      var card = h('div', { class: 'card tim-card' },
        h('div', { class: 'card-h' }, h('div', {}, h('h3', { style: 'margin:0', text: t.nama }), h('div', { class: 'hint', text: timCountText(d.rows.filter(function (r) { return r.tim === t.nama; })) }))),
        t.kepala.map(function (r) { return head(r); }));
      t.subs.forEach(function (sb) {
        var sec = h('div', { class: 'tim-sub' }, h('div', { class: 'tim-sub-h' }, h('b', { text: sb.nama }), h('span', { class: 'hint', text: ' · ' + timCountText(d.rows.filter(function (r) { return r.tim === t.nama && r.sub === sb.nama; })) })),
          sb.pj.map(function (r) { return head(r, 'Penanggung Jawab'); }));
        if (sb.rows.length) {
          sec.appendChild(h('div', { class: 'tbl-wrap' }, h('table', { class: 'tbl' },
            h('thead', {}, h('tr', {}, ['No', 'Jabatan', 'Kelas', 'Nama', showNip ? 'NIP' : null, 'Gol.', 'Status', 'Ket.', d.canEdit ? '' : null].filter(function (x) { return x !== null; }).map(function (x, i) { return h('th', { class: x === 'No' || x === 'Kelas' ? 'num' : '', text: x }); }))),
            h('tbody', {}, sb.rows.map(function (r, i) {
              return h('tr', {}, h('td', { class: 'num', text: String(i + 1) }), h('td', { text: r.jabatan, title: r.nd && r.nd.jabatan !== r.jabatan ? 'Di nota dinas: ' + r.nd.jabatan : '' }), h('td', { class: 'num', text: r.kelas || '—' }), h('td', {}, h('b', { text: r.nama }), ndNote(r)),
                showNip ? h('td', { text: r.nip || '—' }) : null, h('td', { text: r.gol || '—' }), h('td', { text: r.status || '—' }), h('td', {}, flag(r)), d.canEdit ? h('td', {}, editBtn(r)) : null);
            })))));
        }
        card.appendChild(sec);
      });
      box.appendChild(card);
    });
  }
  function ndNote(r) {
    if (!r.nd) return null;
    var bare = function (x) { return String(x || '').split(',')[0].replace(/\b(Prof|Dr|Drs|Dra|Ir|Hj|H)\.\s*/gi, '').toLowerCase().replace(/[^a-z]/g, ''); };
    return bare(r.nd.nama) !== bare(r.nama) ? h('div', { class: 'unit-split', text: 'di nota dinas: ' + r.nd.nama }) : null;
  }
  $('timCari').addEventListener('input', renderTimList);
  $('timFilter').addEventListener('change', renderTimList);

  function timForm(r, pre) {
    var d = S.tim, tims = [], subs = [];
    d.rows.forEach(function (x) { if (tims.indexOf(x.tim) < 0) tims.push(x.tim); if (x.sub && subs.indexOf(x.sub) < 0) subs.push(x.sub); });
    var inp = function (v, o) { return h('input', Object.assign({ value: v || '' }, o || {})); };
    var f = { tim: inp(r ? r.tim : '', { list: 'dlTim', maxlength: 120 }), sub: inp(r ? r.sub : '', { list: 'dlSub', maxlength: 160, placeholder: 'kosongkan untuk ketua tim / kepala' }),
      jabatan: inp(r ? r.jabatan : pre ? pre.jabatan : '', { maxlength: 150 }), kelas: inp(r ? r.kelas : '', { type: 'number', min: 1, max: 17 }), nama: inp(r ? r.nama : pre ? pre.nama : '', { maxlength: 120 }),
      nip: inp(r ? (d.masked ? '' : r.nip) : pre && !d.masked ? pre.nip : '', { maxlength: 18, inputmode: 'numeric', placeholder: r && d.masked && r.nip ? 'Tersimpan: ' + r.nip + ' — isi untuk mengganti' : '18 digit; kosongkan untuk alih daya' }),
      gol: inp(r ? r.gol : pre ? pre.gol : '', { maxlength: 20, placeholder: 'mis. III/b, IX, Alih Daya' }), ket: inp(r ? r.ket : '', { maxlength: 120, placeholder: 'mis. Tubel' }) };
    var peran = h('select', {}, d.peranList.map(function (x) { return h('option', { value: x, text: x }); })); peran.value = r ? r.peran : 'Anggota';
    var full = { style: 'grid-column:1/-1' }, err = h('div', { class: 'msg err hidden' });
    openModal([h('h3', { text: r ? 'Ubah penempatan: ' + (r.nama || r.peran + ' (lowong)') : 'Tambah anggota tim kerja' }),
      h('datalist', { id: 'dlTim' }, tims.map(function (x) { return h('option', { value: x }); })), h('datalist', { id: 'dlSub' }, subs.map(function (x) { return h('option', { value: x }); })),
      h('div', { class: 'form-2' }, h('label', full, 'Tim kerja / subbagian', f.tim), h('label', full, 'Sub-tim (PJ / fungsi)', f.sub), h('label', {}, 'Peran', peran), h('label', {}, 'Kelas jabatan', f.kelas),
        h('label', full, 'Jabatan', f.jabatan), h('label', full, 'Nama (kosongkan bila jabatan ketua/kepala masih lowong)', f.nama), h('label', {}, 'NIP', f.nip), h('label', {}, 'Golongan', f.gol), h('label', full, 'Keterangan', f.ket)), err,
      h('div', { class: 'row end' },
        r ? h('button', { class: 'btn ghost', style: 'margin-right:auto', text: 'Hapus dari tim', onclick: function () {
          var nm = r.nama || ('Jabatan ' + r.peran + ' (lowong)');
          confirmModal('Hapus ' + nm, [h('p', { text: nm + ' akan dihapus dari ' + r.tim + (r.sub ? ' / ' + r.sub : '') + '.' })], 'Hapus', function () {
            loading(true); withToken('apiDeleteTimAnggota', r.id).then(function () { toast(nm + ' dihapus dari tim kerja.'); loadTim(); })
              .catch(function (e) { toast(e.message); }).finally(function () { loading(false); });
          }, true);
        } }) : null,
        h('button', { class: 'btn ghost', text: 'Batal', onclick: closeModal }),
        h('button', { class: 'btn primary', text: 'Simpan', onclick: function () {
          var data = { id: r ? r.id : '', peran: peran.value }; Object.keys(f).forEach(function (k) { data[k] = f[k].value.trim(); });
          if (r && d.masked && !data.nip) data.nip = r.nip; // tetap
          loading(true);
          withToken('apiSaveTimAnggota', data).then(function () { closeModal(); toast('Penempatan tersimpan.'); loadTim(); })
            .catch(function (e) { msg(err, e.message, 'err'); }).finally(function () { loading(false); });
        } }))]);
    $('modalCard').classList.add('wide');
  }

  function timMetaFields(m) {
    m = m || {};
    return { nomor: h('input', { value: m.nomor || '', maxlength: 120, placeholder: 'mis. 3757/DST/B2/OT.00.01/2026' }), tanggal: h('input', { value: m.tanggal || '', maxlength: 60, placeholder: 'mis. 1 Oktober 2026' }),
      berlaku: h('input', { value: m.berlaku || '', maxlength: 60, placeholder: 'mis. 1 Oktober 2026' }), perihal: h('input', { value: m.perihal || 'Tim Kerja Direktorat Pembelajaran dan Kemahasiswaan', maxlength: 200 }),
      mencabut: h('input', { value: m.mencabut || '', maxlength: 200, placeholder: 'nota dinas sebelumnya yang dicabut (opsional)' }) };
  }
  function timMetaLabels(f) {
    return [h('label', {}, 'Nomor nota dinas', f.nomor), h('div', { class: 'row' }, h('label', {}, 'Tanggal', f.tanggal), h('label', {}, 'Berlaku mulai', f.berlaku)),
      h('label', {}, 'Perihal', f.perihal), h('label', {}, 'Mencabut', f.mencabut)];
  }
  $('btnTimAdd').addEventListener('click', function () { if (S.tim) timForm(null); });
  $('btnTimMeta').addEventListener('click', function () {
    var f = timMetaFields(S.tim && S.tim.meta), err = h('div', { class: 'msg err hidden' });
    openModal([h('h3', { text: 'Dasar penempatan tim kerja' })].concat(timMetaLabels(f), [err,
      h('div', { class: 'row end' }, h('button', { class: 'btn ghost', text: 'Batal', onclick: closeModal }),
        h('button', { class: 'btn primary', text: 'Simpan', onclick: function () {
          var m = {}; Object.keys(f).forEach(function (k) { m[k] = f[k].value.trim(); });
          loading(true); withToken('apiSaveTimMeta', m).then(function () { closeModal(); toast('Dasar nota dinas diperbarui.'); loadTim(); })
            .catch(function (e) { msg(err, e.message, 'err'); }).finally(function () { loading(false); });
        } }))]));
  });

  var TIM_COLS = [['Tim kerja', 'tim'], ['Sub-tim (PJ / fungsi)', 'sub'], ['Peran', 'peran'], ['Jabatan', 'jabatan'], ['Kelas', 'kelas'], ['Nama', 'nama'], ['NIP', 'nip'], ['Golongan', 'gol'], ['Keterangan', 'ket']];
  $('btnTimXlsx').addEventListener('click', function () {
    var d = S.tim; if (!d || !d.rows.length) return toast('Belum ada data tim kerja.');
    var cols = TIM_COLS.filter(function (c) { return !(c[1] === 'nip' && d.nipHidden); });
    loading(true);
    withToken('apiLogReport', 'xlsx', { names: true, filter: 'Tim kerja · ' + d.rows.length + ' pegawai' }).then(ensureXlsx).then(function () {
      var ws = XLSX.utils.aoa_to_sheet([cols.map(function (c) { return c[0]; }).concat(['Status'])].concat(d.rows.map(function (r) { return cols.map(function (c) { return r[c[1]] || ''; }).concat([r.status]); })));
      ws['!cols'] = cols.map(function (c) { return { wch: /Tim|Sub|Jabatan|Nama/.test(c[0]) ? 34 : 14 }; }).concat([{ wch: 10 }]);
      var m = d.meta || {};
      var meta = XLSX.utils.aoa_to_sheet([['SUSUNAN TIM KERJA — RAHASIA / INTERNAL'], ['Nomor nota dinas', m.nomor], ['Tanggal', m.tanggal], ['Berlaku mulai', m.berlaku], ['Perihal', m.perihal], ['Mencabut', m.mencabut], [],
        ['Petunjuk', 'Untuk pemutakhiran: ubah lembar "Tim Kerja" (jangan ubah judul kolom), lalu unggah melalui tombol "Impor susunan baru". Kolom Peran: ' + d.peranList.join(' / ') + '.'],
        ['Peringatan', 'Dokumen internal. Jangan disebarluaskan.']]);
      meta['!cols'] = [{ wch: 20 }, { wch: 90 }];
      var wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, ws, 'Tim Kerja'); XLSX.utils.book_append_sheet(wb, meta, 'Keterangan');
      XLSX.writeFile(wb, 'Tim_Kerja_Belmawa_' + dateTag() + '.xlsx'); toast('Susunan tim kerja diunduh.');
    }).catch(function (e) { toast(e.message); }).finally(function () { loading(false); });
  });

  $('btnTimImport').addEventListener('click', function () {
    var file = h('input', { type: 'file', accept: '.xlsx,.xls' }), f = timMetaFields(null), info = h('div', { class: 'hint' }), err = h('div', { class: 'msg err hidden' }), parsed = null;
    file.addEventListener('change', function () {
      parsed = null; info.textContent = 'Membaca file…';
      ensureXlsx().then(function () { return file.files[0].arrayBuffer(); }).then(function (buf) {
        var wb = XLSX.read(buf, { type: 'array' }), ws = wb.Sheets['Tim Kerja'] || wb.Sheets[wb.SheetNames[0]];
        var aoa = XLSX.utils.sheet_to_json(ws, { header: 1, raw: false, defval: '' });
        var norm = function (x) { return String(x || '').toLowerCase().replace(/[^a-z]/g, ''); };
        var hr = aoa[0] || [], idx = {};
        TIM_COLS.forEach(function (c) { var k = hr.map(norm).indexOf(norm(c[0])); if (k < 0 && c[1] === 'sub') k = hr.map(norm).findIndex(function (x) { return /^subtim/.test(x); }); idx[c[1]] = k; });
        if (idx.tim < 0 || idx.nama < 0) throw new Error('Kolom "Tim kerja" dan "Nama" tidak ditemukan. Gunakan format dari tombol "Ekspor Excel".');
        parsed = aoa.slice(1).filter(function (r) { return String(r[idx.nama] || '').trim(); }).map(function (r) { var o = {}; TIM_COLS.forEach(function (c) { o[c[1]] = idx[c[1]] >= 0 ? String(r[idx[c[1]]] || '').trim() : ''; }); if (!o.peran) o.peran = 'Anggota'; return o; });
        var per = {}; parsed.forEach(function (o) { per[o.tim] = (per[o.tim] || 0) + 1; });
        info.textContent = parsed.length + ' anggota terbaca: ' + Object.keys(per).map(function (k) { return k + ' (' + per[k] + ')'; }).join(', ') + '.';
        var mm = wb.Sheets['Keterangan'] ? XLSX.utils.sheet_to_json(wb.Sheets['Keterangan'], { header: 1, raw: false, defval: '' }) : [];
        mm.forEach(function (r) { var k = norm(r[0]); var map = { nomornotadinas: 'nomor', tanggal: 'tanggal', berlakumulai: 'berlaku', perihal: 'perihal', mencabut: 'mencabut' }; if (map[k] && r[1] && !f[map[k]].value) f[map[k]].value = r[1]; });
      }).catch(function (e) { parsed = null; info.textContent = ''; msg(err, e.message, 'err'); });
    });
    openModal([h('h3', { text: 'Impor susunan tim kerja baru' }),
      h('p', { class: 'hint', text: 'Gunakan file dari "Ekspor Excel" yang sudah dimutakhirkan sesuai nota dinas baru. Seluruh susunan akan diganti; susunan lama disimpan di arsip (lembar TIM_KERJA_ARSIP).' }),
      h('label', {}, 'File Excel', file), info].concat(timMetaLabels(f), [err,
      h('div', { class: 'row end' }, h('button', { class: 'btn ghost', text: 'Batal', onclick: closeModal }),
        h('button', { class: 'btn primary', text: 'Ganti susunan', onclick: function () {
          if (!parsed || !parsed.length) return msg(err, 'Pilih file Excel terlebih dahulu.', 'err');
          var m = {}; Object.keys(f).forEach(function (k) { m[k] = f[k].value.trim(); });
          loading(true); withToken('apiReplaceTimKerja', parsed, m).then(function (r) { closeModal(); toast('Susunan tim kerja diganti (' + r.jumlah + ' anggota).'); loadTim(); })
            .catch(function (e) { msg(err, e.message, 'err'); }).finally(function () { loading(false); });
        } }))]));
    $('modalCard').classList.add('wide');
  });

  $('btnTimPdf').addEventListener('click', function () {
    var d = S.tim; if (!d || !d.rows.length) return toast('Belum ada data tim kerja.');
    var m = d.meta || {}, showNip = !d.nipHidden, by = (S.user && (S.user.nama || S.user.username)) || '', at = new Date().toLocaleString('id-ID', { dateStyle: 'long', timeStyle: 'short' });
    loading(true);
    withToken('apiLogReport', 'pdf', { names: true, filter: 'Tim kerja · ' + d.rows.length + ' pegawai' }).then(function () {
      var area = clear($('printArea'));
      var wrap = h('div', { class: 'rp rp-tim' }, h('div', { class: 'rp-head' },
        h('div', {}, h('div', { class: 'rp-title', text: 'Susunan Tim Kerja' }), h('div', { class: 'rp-sub', text: 'Direktorat Pembelajaran dan Kemahasiswaan' }),
          h('div', { class: 'rp-sub', text: m.nomor ? 'Nota Dinas Nomor ' + m.nomor + (m.tanggal ? ', ' + m.tanggal : '') + (m.berlaku ? ' · berlaku ' + m.berlaku : '') : '' })),
        h('div', { class: 'rp-meta' }, h('div', { class: 'rp-conf', text: 'INTERNAL' }), h('div', { text: 'Dicetak oleh ' + by }), h('div', { text: at }))));
      timGroups(d.rows, d.lowong).forEach(function (t) {
        wrap.appendChild(h('h2', { text: t.nama + ' (' + timCountText(t.rows) + ')' }));
        t.kepala.forEach(function (r) { wrap.appendChild(h('p', { class: 'rp-lead', text: r.peran + ': ' + (r.lowong ? 'belum ditetapkan (lowong)' : r.nama) + (r.jabatan ? ' — ' + r.jabatan : '') + (showNip && r.nip ? ' · ' + r.nip : '') + (r.gol ? ' · ' + r.gol : '') })); });
        t.subs.forEach(function (sb) {
          wrap.appendChild(h('h3', { class: 'rp-subh', text: sb.nama + ' (' + timCountText(sb.all) + ')' + (sb.pj.length ? ' — PJ: ' + sb.pj.map(function (r) { return r.nama; }).join(', ') : '') }));
          wrap.appendChild(h('table', {}, h('thead', {}, h('tr', {}, ['No', 'Jabatan', 'Kelas', 'Nama', showNip ? 'NIP' : null, 'Gol.', 'Ket.'].filter(Boolean).map(function (x) { return h('th', { text: x }); }))),
            h('tbody', {}, sb.all.map(function (r, i) {
              return h('tr', {}, h('td', { text: String(i + 1) }), h('td', { text: r.jabatan + (r.peran === 'Penanggung Jawab' ? ' (PJ)' : '') }), h('td', { text: r.kelas }), h('td', { text: r.nama }),
                showNip ? h('td', { class: 'nw', text: r.nip }) : null, h('td', { text: r.gol }), h('td', { text: timKetTxt(r) }));
            }))));
        });
      });
      wrap.appendChild(h('div', { class: 'rp-foot', text: 'INTERNAL — Dokumen ini hanya untuk pengguna aplikasi kepegawaian. Jangan disebarluaskan. Dicetak oleh ' + by + ', ' + at + '.' }));
      area.appendChild(wrap);
      document.body.classList.add('printing');
      var done = function () { document.body.classList.remove('printing'); clear($('printArea')); window.removeEventListener('afterprint', done); };
      window.addEventListener('afterprint', done);
      setTimeout(function () { window.print(); }, 150);
    }).catch(function (e) { toast(e.message); }).finally(function () { loading(false); });
  });

  function exportLayanan() {
    var P = S.layPanel, list = layRows();
    if (!list.length) return toast('Tidak ada data untuk diunduh.');
    var map = {
      ultah: { name: 'Ulang_Tahun_Pegawai', cols: [['No', null], ['Tanggal', function (u) { return u.tgl + ' ' + BULAN[u.bulan - 1]; }], ['Nama', 'nama'], ['Jabatan', 'jabatan'], ['Unit kerja', 'unit']] },
      pribadi: { name: 'Data_Pribadi_Pegawai', cols: [['No', null], ['Nama', 'nama'], ['NIP', 'nip'], ['Tanggal lahir', 'tgl_lahir'], ['Alamat', 'alamat'], ['Nomor HP', 'no_hp'], ['Status pernikahan', 'status_kawin'], ['Jumlah anak', 'jml_anak']] },
      pensiun: { name: 'Nominatif_Pensiun', cols: [['No', null], ['Nama', 'nama'], ['NIP', 'nip'], ['Jabatan', 'jabatan'], ['Golongan', 'golongan'], ['Usia', 'usia'], ['BUP', 'bup'], ['TMT pensiun', 'tmtPensiun']] },
      kedudukan: { name: 'Nominatif_Kedudukan', cols: [['No', null], ['Nama', 'nama'], ['NIP', 'nip'], ['Jabatan', 'jabatan'], ['Kedudukan', 'kedBase'], ['Kategori tugas belajar', 'tubel_kategori'], ['Mulai', 'tubel_mulai'], ['Selesai', 'tubel_selesai'], ['Nomor SK tugas belajar', 'no_sk_tubel'], ['Tempat BKO', 'bko_tempat'], ['Nomor SK BKO', 'no_sk_bko']] },
      jabatan: { name: 'Nominatif_Jabatan', cols: [['No', null], ['Nama', 'nama'], ['NIP', 'nip'], ['Jenis jabatan', 'jenis_jabatan'], ['Jabatan', 'jabatan'], ['Kelas jabatan', 'kelas_jabatan'], ['Kelas peta jabatan', 'kelasPeta'], ['TMT jabatan', 'tmt_jabatan'], ['No. SK jabatan', 'no_sk_jabatan']] },
      kgb: { name: 'Nominatif_KGB', cols: [['No', null], ['Nama', 'nama'], ['NIP', 'nip'], ['Golongan', 'golongan'], ['TMT KGB terakhir', 'tmt_kgb'], ['KGB berikutnya', 'kgbNext'], ['Keterangan', function (r) { return r.kgbEst ? 'perkiraan dari TMT CPNS' : ''; }]] },
      kp: { name: 'Nominatif_KP', cols: [['No', null], ['Nama', 'nama'], ['NIP', 'nip'], ['Jabatan', 'jabatan'], ['Golongan', 'golongan'], ['Naik ke', 'kpNaikKe'], ['TMT golongan', 'tmt_gol'], ['Pendidikan', 'pendidikan'], ['Periode', 'kpPeriode']] },
      slks: { name: 'Nominatif_Satyalancana', cols: [['No', null], ['Nama', 'nama'], ['NIP', 'nip'], ['Masa kerja', 'masaKerja'], ['Memenuhi syarat', function (r) { return r.slksEligible.map(function (n) { return roman(n) + ' tahun'; }).join(', '); }]] },
      usulan: { name: 'Usulan_Layanan', cols: [['No', null], ['ID', 'id'], ['Jenis', 'jenis'], ['Nama', 'nama'], ['NIP', 'nip'], ['Detail', 'detail'], ['Target', 'target'], ['Status', 'status'], ['Catatan', 'catatan']] }
    }[P];
    loading(true);
    withToken('apiLogReport', 'xlsx', { filter: map.name + ' (' + list.length + ' baris)' }).then(ensureXlsx).then(function () {
      var aoa = [map.cols.map(function (c) { return c[0]; })].concat(list.map(function (r, i) {
        return map.cols.map(function (c) { return c[1] === null ? i + 1 : typeof c[1] === 'function' ? c[1](r) : (r[c[1]] == null ? '' : r[c[1]]); });
      }));
      var ws = XLSX.utils.aoa_to_sheet(aoa);
      ws['!cols'] = map.cols.map(function (c) { return { wch: Math.max(6, c[0].length + 4, c[0] === 'Nama' || c[0] === 'Jabatan' ? 32 : 18) }; });
      var wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, ws, 'Nominatif');
      XLSX.writeFile(wb, map.name + '_' + dateTag() + '.xlsx');
      toast('Nominatif diunduh.');
    }).catch(function (e) { toast(e.message); }).finally(function () { loading(false); });
  }

  /* ================= DAFTAR PEGAWAI (di dashboard) ================= */
  var PAGE = 25;
  $('btnSearch').addEventListener('click', function () { S.listPage = 0; loadList(); });
  $('qList').addEventListener('keydown', function (e) { if (e.key === 'Enter') { S.listPage = 0; loadList(); } });
  var LIST_COLS = [['Nama', 'nama'], ['NIP', 'nip'], ['Jenis', 'status'], ['Gol.', 'golongan'], ['Jabatan', 'jabatan'], ['Kelas', 'kelas', 1], ['Pendidikan', 'pendidikan'], ['Unit', 'unit_kerja'], ['Usia', 'usia', 1], ['Masa kerja', 'masa_kerja'], ['Pensiun', 'tmt_pensiun']];

  function loadList() {
    var card = $('empCard');
    var allowed = S.user && (S.user.role === 'ADMIN' || S.user.role === 'PENGELOLA');
    show(card, !!allowed);
    if (!allowed || !S.token) return;
    withToken('apiGetDetail', S.filters, $('qList').value).then(function (r) {
      S.listRows = r.rows; S.listMasked = r.masked; S.listTotal = r.total;
      S.listPage = Math.min(S.listPage || 0, Math.max(0, Math.ceil(r.rows.length / PAGE) - 1));
      renderListPage();
    }).catch(function (err) { toast(err.message); });
  }

  function renderListPage() {
    var rows = S.listRows || [], pages = Math.max(1, Math.ceil(rows.length / PAGE)), pg = S.listPage || 0;
    $('empTitle').textContent = 'Daftar pegawai sesuai filter (' + fmt(S.listTotal || 0) + ')';
    $('listInfo').textContent = 'Filter: ' + filterText() + ($('qList').value ? ' · pencarian "' + $('qList').value + '"' : '') +
      (S.listTotal > rows.length ? ' · ditampilkan ' + fmt(rows.length) + ' pertama' : '') + (S.listMasked ? ' · NIP disamarkan' : '');
    var t = clear($('tblList'));
    var slice = rows.slice(pg * PAGE, pg * PAGE + PAGE).map(function (r, i) { var o = Object.assign({}, r); o.no = pg * PAGE + i + 1; return o; });
    append(t, dataTable([['No', 'no', 1]].concat(LIST_COLS), slice).childNodes);
    var pager = clear($('pager'));
    if (pages > 1) {
      append(pager, [
        h('button', { class: 'btn ghost sm', text: '‹ Sebelumnya', disabled: pg === 0, onclick: function () { S.listPage = pg - 1; renderListPage(); } }),
        h('span', { text: 'Halaman ' + (pg + 1) + ' dari ' + pages }),
        h('button', { class: 'btn ghost sm', text: 'Berikutnya ›', disabled: pg >= pages - 1, onclick: function () { S.listPage = pg + 1; renderListPage(); } })
      ]);
    }
  }

  /* ================= IMPOR ================= */
  var FIELD_DEF = [
    ['nip', 'NIP', ['nip', 'nipbaru', 'nip18', 'nomorindukpegawai'], true, 'Dipakai untuk menurunkan tgl lahir, TMT CPNS, JK bila kolomnya tidak ada'],
    ['nama', 'Nama', ['namapegawai', 'nama', 'namalengkap'], true],
    ['gelar_depan', 'Gelar depan', ['gelardepan'], false, 'Digabung ke nama, tidak disimpan terpisah'],
    ['gelar_belakang', 'Gelar belakang', ['gelarbelakang'], false, 'Digabung ke nama, tidak disimpan terpisah'],
    ['status', 'Jenis pegawai (PNS/PPPK)', ['jenispegawai', 'statuspegawai', 'statuskepegawaian', 'status', 'jenisasn']],
    ['kedudukan', 'Kedudukan PNS', ['kedudukanpns', 'kedudukan', 'kedudukanhukum']],
    ['golongan', 'Golongan', ['namagolongan', 'golongan', 'golonganruang', 'golru', 'gol', 'pangkatgolongan'], false, 'Golongan romawi saja (mis. IX) dianggap PPPK bila tidak ada kolom jenis pegawai'],
    ['tmt_gol', 'TMT Golongan', ['tmtgolongan', 'tmtgol', 'tmtpangkat', 'tmt'], false, 'Kolom "TMT" dibaca sebagai TMT golongan — periksa'],
    ['jabatan', 'Jabatan', ['jabatan', 'namajabatan']],
    ['jenis_jabatan', 'Jenis jabatan', ['jenisjabatan']],
    ['jenjang', 'Jenjang jabatan', ['jenjangjabatan', 'jenjang']],
    ['eselon', 'Eselon', ['eselon', 'eselon14', 'eselonjabatan'], false, 'Untuk menentukan JPT / Administrator / Pengawas'],
    ['tmt_jabatan', 'TMT Jabatan', ['tmtjabatan', 'tmttgllantik', 'tgllantik', 'tmtlantik']],
    ['kelas_jabatan', 'Kelas jabatan', ['kelasjabatan', 'kelasjab', 'kelas']],
    ['unit_kerja', 'Unit organisasi', ['namaunor', 'unitorganisasi', 'unitkerja', 'unor', 'unit']],
    ['satker', 'Satker', ['namasatker', 'satker', 'satuankerja']],
    ['eselon1', 'Unit eselon I', ['eselon1', 'uniteselon1', 'eseloni']],
    ['unor_induk', 'Unor induk', ['unorinduk', 'unitinduk']],
    ['jk', 'Jenis kelamin', ['jeniskelamin', 'jk', 'kelamin', 'gender']],
    ['tgl_lahir', 'Tanggal lahir', ['tgllahir', 'tanggallahir', 'tgllhr', 'tanggallhr']],
    ['tmt_cpns', 'TMT CPNS / pengangkatan', ['tmtcpns', 'tmtpengangkatan', 'tmtasn']],
    ['bup', 'BUP (batas usia pensiun)', ['bup', 'batasusiapensiun'], false, 'Bila diisi, dipakai untuk proyeksi pensiun'],
    ['pendidikan', 'Pendidikan terakhir', ['pendidikanterakhir', 'tingkatpendidikan', 'jenjangpendidikan', 'pendidikan']],
    ['jurusan', 'Jurusan / prodi', ['jurusan', 'programstudi', 'prodi', 'namapendidikan']],
    ['no_hp', 'Nomor HP', ['nomorhp', 'nohp', 'hp', 'nomorhandphone', 'handphone', 'nomorponsel', 'nomortelepon', 'notelp', 'telp', 'telepon', 'nomorwa', 'nowa']],
    ['alamat', 'Alamat', ['alamat', 'alamatrumah', 'alamatdomisili', 'alamattinggal']],
    ['status_kawin', 'Status pernikahan', ['statuspernikahan', 'statusperkawinan', 'statuskawin', 'statusnikah']],
    ['jml_anak', 'Jumlah anak', ['jumlahanak', 'jmlanak', 'anak']]
  ];
  var EXACT_ONLY = { eselon1: 1, eselon: 1, bup: 1, tmt_gol: 0, no_hp: 1, jml_anak: 1, alamat: 1 };
  var SENSITIVE = { nip: 1, nama: 1, tgl_lahir: 1, jk: 1, gelar_depan: 1, gelar_belakang: 1, no_hp: 1, alamat: 1 };
  /** Kolom yang TIDAK PERNAH boleh dikirim ke server, walau dipilih di pemetaan. */
  var BLOCKED = /^(nik|noktp|ktp|nokk|bpjs)$|^(email|surel|nomordarurat|kontakdarurat|hpdarurat|tempatlahir|npwp|norek|nomorrekening|rekening|agama)/;
  var DATE_FIELDS = { tgl_lahir: 1, tmt_cpns: 1, tmt_gol: 1, tmt_jabatan: 1 };
  var normH = function (s) { return String(s || '').toLowerCase().replace(/[^a-z0-9]/g, ''); };

  function ensureXlsx() {
    if (window.XLSX) return Promise.resolve();
    return new Promise(function (res, rej) {
      var s = document.createElement('script'); s.src = XLSX_URL; s.onload = res;
      s.onerror = function () { rej(new Error('Pustaka pembaca Excel gagal dimuat. Periksa koneksi internet.')); };
      document.head.appendChild(s);
    });
  }

  $('btnPick').addEventListener('click', function () { $('inFile').click(); });
  $('inFile').addEventListener('change', function () { if (this.files[0]) readFile(this.files[0]); });
  var drop = $('drop');
  ['dragenter', 'dragover'].forEach(function (ev) { drop.addEventListener(ev, function (e) { e.preventDefault(); drop.classList.add('over'); }); });
  ['dragleave', 'drop'].forEach(function (ev) { drop.addEventListener(ev, function (e) { e.preventDefault(); drop.classList.remove('over'); }); });
  drop.addEventListener('drop', function (e) { if (e.dataTransfer.files[0]) readFile(e.dataTransfer.files[0]); });

  function readFile(file) {
    msg($('impMsg'), '');
    if (!/\.(xlsx|xls|csv)$/i.test(file.name)) return msg($('impMsg'), 'Format file harus .xlsx, .xls, atau .csv.', 'err');
    if (file.size > 15 * 1024 * 1024) return msg($('impMsg'), 'Ukuran file maksimal 15 MB.', 'err');
    loading(true);
    ensureXlsx().then(function () {
      return new Promise(function (res, rej) {
        var fr = new FileReader();
        fr.onload = function () { res(fr.result); };
        fr.onerror = function () { rej(new Error('File tidak dapat dibaca.')); };
        fr.readAsArrayBuffer(file);
      });
    }).then(function (buf) {
      S.wb = XLSX.read(buf, { type: 'array', cellDates: false });
      S.file = file.name;
      var best = S.wb.SheetNames[0], bestScore = -1;
      S.wb.SheetNames.forEach(function (n) { var p = parseSheet(S.wb.Sheets[n]); if (p.score > bestScore) { bestScore = p.score; best = n; } });
      var sel = $('mapSheet'); clear(sel);
      S.wb.SheetNames.forEach(function (n) { sel.appendChild(h('option', { value: n, text: 'Sheet: ' + n })); });
      sel.value = best; show(sel, S.wb.SheetNames.length > 1);
      buildMapping(best);
    }).catch(function (err) { msg($('impMsg'), err.message || 'File tidak dapat dibaca.', 'err'); })
      .finally(function () { loading(false); $('inFile').value = ''; });
  }
  $('mapSheet').addEventListener('change', function () { buildMapping(this.value); });

  function parseSheet(ws) {
    if (!ws || !ws['!ref']) return { score: 0, rows: [], headers: [] };
    var range = XLSX.utils.decode_range(ws['!ref']);
    var aoa = XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: '', blankrows: true });
    var allSyn = {}; FIELD_DEF.forEach(function (f) { f[2].forEach(function (s) { allSyn[s] = 1; }); });
    var hIdx = -1, hScore = 0;
    for (var i = 0; i < Math.min(20, aoa.length); i++) {
      var sc = aoa[i].filter(function (c) { return allSyn[normH(c)]; }).length;
      if (sc > hScore) { hScore = sc; hIdx = i; }
    }
    if (hIdx < 0 || hScore < 2) return { score: 0, rows: [], headers: [] };
    return { score: hScore, headers: aoa[hIdx].map(function (x) { return String(x).trim(); }), hIdx: hIdx, aoa: aoa, range: range, ws: ws };
  }

  function autoMap(headers) {
    var map = {}, used = {};
    var nh = headers.map(normH);
    nh.forEach(function (x, j) { if (BLOCKED.test(x)) used[j] = 1; });
    FIELD_DEF.forEach(function (f) { // pencocokan persis
      for (var s = 0; s < f[2].length && map[f[0]] == null; s++) {
        var idx = nh.indexOf(f[2][s]);
        if (idx >= 0 && !used[idx]) { map[f[0]] = idx; used[idx] = 1; }
      }
    });
    FIELD_DEF.forEach(function (f) { // pencocokan mengandung (sinonim panjang saja)
      if (map[f[0]] != null || EXACT_ONLY[f[0]]) return;
      f[2].filter(function (s) { return s.length >= 6; }).forEach(function (s) {
        if (map[f[0]] != null) return;
        for (var j = 0; j < nh.length; j++) if (!used[j] && nh[j].indexOf(s) >= 0) { map[f[0]] = j; used[j] = 1; return; }
      });
    });
    return map;
  }

  function cellText(p, rowIdx, colIdx, field) {
    var v = p.aoa[rowIdx][colIdx];
    if (field === 'nip') {
      var cell = p.ws[XLSX.utils.encode_cell({ r: p.range.s.r + rowIdx, c: p.range.s.c + colIdx })];
      if (cell && cell.t === 'n') return { v: cell.w && /^\d+$/.test(cell.w) ? cell.w : String(cell.v), numeric: true };
      return { v: String(v == null ? '' : v).replace(/\s/g, '') };
    }
    if (DATE_FIELDS[field] && typeof v === 'number') {
      var dc = XLSX.SSF.parse_date_code(v);
      if (dc) return { v: dc.y + '-' + ('0' + dc.m).slice(-2) + '-' + ('0' + dc.d).slice(-2) };
    }
    return { v: v == null ? '' : String(v).trim() };
  }

  function maskSample(field, v) {
    if (!v) return '';
    if (!SENSITIVE[field]) return v.length > 40 ? v.slice(0, 39) + '…' : v;
    return v.length <= 2 ? '••' : v.slice(0, 2) + '•'.repeat(Math.min(8, v.length - 2));
  }

  function buildMapping(sheetName) {
    var p = parseSheet(S.wb.Sheets[sheetName]);
    if (!p.score) { show($('mapArea'), false); return msg($('impMsg'), 'Baris judul kolom tidak ditemukan. Pastikan file memuat judul kolom seperti "Nama" dan "NIP".', 'err'); }
    var map = autoMap(p.headers);
    var dataRows = [];
    for (var i = p.hIdx + 1; i < p.aoa.length; i++) {
      if (p.aoa[i].some(function (c) { return String(c).trim() !== ''; })) dataRows.push(i);
    }
    S.parsed = { p: p, map: map, dataRows: dataRows, sheet: sheetName };
    $('mapFile').textContent = S.file;
    $('mapRows').textContent = fmt(dataRows.length) + ' baris data';
    var t = clear($('tblMap'));
    append(t, h('thead', {}, h('tr', {}, h('th', { text: 'Data di dashboard' }), h('th', { text: 'Kolom di file' }), h('th', { text: 'Contoh (disamarkan)' }), h('th', { text: 'Catatan' }))));
    var tb = h('tbody');
    FIELD_DEF.forEach(function (f) {
      var sel = h('select', { 'data-field': f[0] }, h('option', { value: '', text: '— tidak ada —' }), p.headers.map(function (hd, j) { return hd && !BLOCKED.test(normH(hd)) ? h('option', { value: String(j), text: hd }) : null; }));
      sel.value = map[f[0]] != null ? String(map[f[0]]) : '';
      var sample = h('td', { class: 'muted' });
      var note = f[4] || (f[3] ? 'Wajib' : (DATE_FIELDS[f[0]] && ['tgl_lahir', 'tmt_cpns'].indexOf(f[0]) >= 0 ? 'Bila kosong, diambil dari NIP' : (f[0] === 'jk' ? 'Bila kosong, diambil dari NIP' : '')));
      var upd = function () {
        var j = sel.value === '' ? null : Number(sel.value);
        S.parsed.map[f[0]] = j;
        var first = '';
        if (j != null) for (var k = 0; k < Math.min(30, dataRows.length) && !first; k++) first = cellText(p, dataRows[k], j, f[0]).v;
        sample.textContent = j == null ? '' : (maskSample(f[0], first) || '(kosong)');
      };
      sel.addEventListener('change', upd); upd();
      tb.appendChild(h('tr', {}, h('td', {}, h('b', { text: f[1] })), h('td', {}, sel), sample, h('td', { class: 'hint', text: note })));
    });
    t.appendChild(tb);
    var mappedIdx = {}; Object.keys(map).forEach(function (k) { if (map[k] != null) mappedIdx[map[k]] = 1; });
    var ignored = p.headers.filter(function (hd, j) { return hd && !mappedIdx[j]; });
    var blocked = p.headers.filter(function (hd) { return BLOCKED.test(normH(hd)); });
    var info = h('tr', {}, h('td', { colspan: 4, class: 'hint' },
      ignored.length ? 'Kolom yang tidak diimpor (tidak dikirim ke server): ' + ignored.join(', ') + '.' : '',
      blocked.length ? h('div', {}, h('b', { text: 'Kolom data pribadi berikut selalu diblokir: ' + blocked.join(', ') + '.' })) : null));
    tb.appendChild(info);
    show($('mapArea'), true); show($('drop'), false);
  }

  $('btnCancelImp').addEventListener('click', resetImport);
  function resetImport() { S.wb = null; S.parsed = null; clear($('tblMap')); show($('mapArea'), false); show($('drop'), true); }

  $('btnDoImp').addEventListener('click', function () {
    var P = S.parsed; if (!P) return;
    if (P.map.nama == null && P.map.nip == null) return msg($('impMsg'), 'Minimal kolom Nama atau NIP harus dipetakan.', 'err');
    var rows = [], numericNip = 0;
    P.dataRows.forEach(function (ri) {
      var o = {};
      FIELD_DEF.forEach(function (f) {
        var j = P.map[f[0]]; if (j == null || BLOCKED.test(normH(P.p.headers[j]))) return;
        var c = cellText(P.p, ri, j, f[0]); o[f[0]] = c.v; if (c.numeric) numericNip++;
      });
      if (o.gelar_depan || o.gelar_belakang) {
        o.nama = [o.gelar_depan, o.nama].filter(Boolean).join(' ') + (o.gelar_belakang ? ', ' + o.gelar_belakang : '');
      }
      delete o.gelar_depan; delete o.gelar_belakang;
      if (o.nama || o.nip) rows.push(o);
    });
    var warnNip = numericNip && rows.some(function (r) { return r.nip && r.nip.replace(/\D/g, '').length !== 18; });
    var oldTotal = (S.meta && S.meta.total) || 0;
    confirmModal('Impor data pegawai',
      [h('p', { text: 'Data lama (' + fmt(oldTotal) + ' pegawai) akan DIGANTI dengan ' + fmt(rows.length) + ' baris dari file ini.' }),
        warnNip ? h('p', { class: 'msg err', text: 'Perhatian: sebagian NIP tersimpan sebagai angka di Excel sehingga digitnya bisa rusak. Sebaiknya format kolom NIP sebagai Teks di file sumber.' }) : null,
        h('p', { class: 'hint', text: 'Kolom yang tidak dipetakan tidak dikirim ke server.' })],
      'Impor sekarang', function () {
        loading(true);
        withToken('apiImport', rows, S.file).then(function (r) {
          resetImport();
          msg($('impMsg'), 'Berhasil mengimpor ' + fmt(r.imported) + ' pegawai.' + (r.warnings.length ? ' Catatan: ' + r.warnings.slice(0, 8).join('; ') : '') +
            (r.konflik ? ' ⚠ ' + fmt(r.konflik) + ' pegawai memiliki data impor yang berubah dari hasil pemutakhiran — tinjau di Layanan Kepegawaian › Kelengkapan Data.' : ''), 'ok');
          S.lay = null;
          loadImports(); return loadMeta().then(loadDashboard);
        }).catch(function (err) { msg($('impMsg'), err.message, 'err'); }).finally(function () { loading(false); });
      });
  });

  function loadImports() {
    withToken('apiGetImports').then(function (list) {
      var t = clear($('tblImports'));
      append(t, dataTable([['Waktu', 'waktu'], ['Oleh', 'oleh'], ['File', 'file'], ['Jumlah', 'jumlah', 1], ['Catatan', 'peringatan']], list).childNodes);
    }).catch(function (err) { toast(err.message); });
  }

  $('btnWipe').addEventListener('click', function () {
    var inp = h('input', { placeholder: 'Ketik HAPUS', maxlength: 10 });
    confirmModal('Hapus semua data pegawai', [h('p', { text: 'Tindakan ini menghapus seluruh data pegawai dari database dan tidak dapat dibatalkan. Ketik HAPUS untuk konfirmasi.' }), inp], 'Hapus permanen', function () {
      loading(true);
      withToken('apiDeleteAllData', inp.value.trim()).then(function () { toast('Data pegawai dihapus.'); return loadMeta().then(loadDashboard); })
        .catch(function (err) { toast(err.message); }).finally(function () { loading(false); });
    }, true);
  });

  /* ================= PENGGUNA ================= */
  function loadUsers() {
    withToken('apiListUsers').then(function (list) {
      var t = clear($('tblUsers'));
      append(t, h('thead', {}, h('tr', {}, ['Username', 'Nama', 'Email (OTP)', 'Peran', 'Status', 'Login terakhir', ''].map(function (x) { return h('th', { text: x }); }))));
      append(t, h('tbody', {}, list.map(function (u) {
        return h('tr', {}, h('td', { text: u.username }), h('td', { text: u.nama }), h('td', { text: u.email }), h('td', {}, h('span', { class: 'pill', text: u.role })),
          h('td', {}, h('span', { class: 'pill ' + (u.active ? 'ok' : 'off'), text: u.active ? 'Aktif' : 'Nonaktif' })), h('td', { text: u.last_login }),
          h('td', {}, h('div', { class: 'row' }, h('button', { class: 'btn ghost sm', text: 'Ubah', onclick: function () { userForm(u); } }),
            h('button', { class: 'btn ghost sm', text: 'Reset password', onclick: function () { resetPw(u); } }))));
      })));
    }).catch(function (err) { toast(err.message); });
  }
  $('btnAddUser').addEventListener('click', function () { userForm(null); });

  function userForm(u) {
    var f = {
      username: h('input', { value: u ? u.username : '', maxlength: 32, disabled: !!u }),
      nama: h('input', { value: u ? u.nama : '', maxlength: 80 }),
      email: h('input', { type: 'email', value: u ? u.email : '', maxlength: 120 }),
      role: h('select', {}, ['PIMPINAN', 'PENGELOLA', 'ADMIN'].map(function (r) { return h('option', { value: r, text: r }); })),
      active: h('select', {}, h('option', { value: '1', text: 'Aktif' }), h('option', { value: '0', text: 'Nonaktif' }))
    };
    f.role.value = u ? u.role : 'PIMPINAN'; f.active.value = !u || u.active ? '1' : '0';
    var err = h('div', { class: 'msg err hidden' });
    openModal([h('h3', { text: u ? 'Ubah pengguna' : 'Tambah pengguna' }),
      h('label', {}, 'Username', f.username), h('label', {}, 'Nama', f.nama),
      h('label', {}, 'Email (wajib, untuk kode OTP)', f.email), h('label', {}, 'Peran', f.role), u ? h('label', {}, 'Status', f.active) : null, err,
      h('div', { class: 'row end' }, h('button', { class: 'btn ghost', text: 'Batal', onclick: closeModal }),
        h('button', { class: 'btn primary', text: 'Simpan', onclick: function () {
          loading(true);
          withToken('apiSaveUser', { username: f.username.value, nama: f.nama.value, email: f.email.value, role: f.role.value, active: f.active.value === '1' })
            .then(function (r) { closeModal(); loadUsers(); if (r.tempPassword) showTemp(f.username.value.trim().toLowerCase(), r.tempPassword); else toast('Tersimpan.'); })
            .catch(function (e) { msg(err, e.message, 'err'); }).finally(function () { loading(false); });
        } }))]);
  }

  function resetPw(u) {
    confirmModal('Reset password', [h('p', { text: 'Buat password sementara baru untuk ' + u.username + '? Sesi aktif pengguna ini akan diakhiri.' })], 'Reset', function () {
      loading(true);
      withToken('apiResetPassword', u.username).then(function (r) { showTemp(u.username, r.tempPassword); })
        .catch(function (e) { toast(e.message); }).finally(function () { loading(false); });
    });
  }

  function showTemp(username, pw) {
    openModal([h('h3', { text: 'Password sementara' }), h('p', { text: 'Username: ' + username }), h('code', { class: 'secret', text: pw }),
      h('p', { class: 'hint', text: 'Sampaikan langsung atau lewat saluran terpisah, jangan lewat grup. Password ini hanya ditampilkan sekali dan wajib diganti saat login pertama.' }),
      h('div', { class: 'row end' }, h('button', { class: 'btn primary', text: 'Selesai', onclick: closeModal }))]);
  }

  /* ================= AUDIT / PENGATURAN / AKUN ================= */
  $('btnAuditRefresh').addEventListener('click', loadAudit);
  function loadAudit() {
    withToken('apiGetAudit').then(function (list) {
      var t = clear($('tblAudit'));
      append(t, dataTable([['Waktu', 'waktu'], ['Pengguna', 'username'], ['Aksi', 'aksi'], ['Keterangan', 'ket']], list).childNodes);
    }).catch(function (err) { toast(err.message); });
  }

  function renderOtp(paused, until) {
    var st = $('otpStatus');
    st.textContent = paused ? '⚠ OTP sedang NONAKTIF sampai ' + until + '. Login hanya memakai password.' : '✓ OTP aktif. Setiap login memerlukan kode yang dikirim ke email pengguna.';
    st.className = 'msg ' + (paused ? 'err' : 'ok');
    show($('otpPauseRow'), !paused); show($('btnOtpResume'), paused);
  }
  $('btnOtpPause').addEventListener('click', function () {
    var hrs = $('otpHours').value;
    confirmModal('Nonaktifkan OTP sementara', [h('p', { text: 'Selama ' + $('otpHours').options[$('otpHours').selectedIndex].text + ', semua pengguna bisa masuk hanya dengan username dan password. OTP akan aktif kembali otomatis.' }),
      h('p', { class: 'hint', text: 'Pastikan semua pengguna memakai password yang kuat. Tindakan ini tercatat di log audit.' })], 'Nonaktifkan', function () {
      loading(true);
      withToken('apiSetOtpPause', Number(hrs)).then(function (r) { renderOtp(r.paused, r.until); toast('OTP dinonaktifkan sampai ' + r.until); })
        .catch(function (e) { toast(e.message); }).finally(function () { loading(false); });
    }, true);
  });
  $('btnOtpResume').addEventListener('click', function () {
    loading(true);
    withToken('apiSetOtpPause', 0).then(function (r) { renderOtp(r.paused, r.until); toast('OTP aktif kembali.'); })
      .catch(function (e) { toast(e.message); }).finally(function () { loading(false); });
  });

  function loadConfig() {
    withToken('apiGetConfig').then(function (cfg) {
      renderOtp(cfg.otpPaused, cfg.otpPausedUntil);
      var form = $('frmCfg');
      Object.keys(cfg).forEach(function (k) { if (form.elements[k]) form.elements[k].value = String(cfg[k]).toUpperCase() === 'TRUE' || String(cfg[k]).toUpperCase() === 'FALSE' ? String(cfg[k]).toUpperCase() : cfg[k]; });
      if (cfg.SESSION_MINUTES) IDLE_MINUTES = Number(cfg.SESSION_MINUTES) || 30;
    }).catch(function (err) { toast(err.message); });
  }
  $('frmCfg').addEventListener('submit', function (e) {
    e.preventDefault();
    var form = this, data = {};
    Array.prototype.forEach.call(form.elements, function (el) { if (el.name) data[el.name] = el.value; });
    loading(true);
    withToken('apiSaveConfig', data).then(function (cfg) { msg($('cfgMsg'), 'Pengaturan tersimpan.', 'ok'); IDLE_MINUTES = Number(cfg.SESSION_MINUTES) || 30; $('tbSatker').textContent = cfg.NAMA_SATKER; })
      .catch(function (err) { msg($('cfgMsg'), err.message, 'err'); }).finally(function () { loading(false); });
  });

  $('frmPw').addEventListener('submit', function (e) {
    e.preventDefault();
    if ($('pwNew').value !== $('pwNew2').value) return msg($('pwMsg'), 'Ulangan password baru tidak sama.', 'err');
    loading(true);
    withToken('apiChangePassword', $('pwOld').value, $('pwNew').value).then(function () {
      ['pwOld', 'pwNew', 'pwNew2'].forEach(function (id) { $(id).value = ''; });
      msg($('pwMsg'), 'Password berhasil diganti.', 'ok');
    }).catch(function (err) { msg($('pwMsg'), err.message, 'err'); }).finally(function () { loading(false); });
  });

  /* ================= MODAL ================= */
  function openModal(children) { var c = clear($('modalCard')); append(c, children); show($('modal'), true); }
  function closeModal() { show($('modal'), false); clear($('modalCard')); $('modalCard').classList.remove('wide'); }
  function confirmModal(title, body, okText, onOk, danger) {
    openModal([h('h3', { text: title }), body, h('div', { class: 'row end' },
      h('button', { class: 'btn ghost', text: 'Batal', onclick: closeModal }),
      h('button', { class: 'btn ' + (danger ? 'danger' : 'primary'), text: okText, onclick: function () { closeModal(); onOk(); } }))]);
  }
  $('modal').addEventListener('click', function (e) { if (e.target === this) closeModal(); });
  document.addEventListener('keydown', function (e) { if (e.key === 'Escape') closeModal(); });

  $('inUser').focus();
})();
