/* Dashboard Monitoring Kontrak Angber — tampilan, penyimpanan lokal, upload Excel dan master data. */
(() => {
  'use strict';
  const H = window.Hitung, X = window.XlsxReader;
  const $ = (s) => document.querySelector(s);
  const $$ = (s) => [...document.querySelectorAll(s)];

  // ---------- Format angka & tanggal (Indonesia) ----------
  const nf = (d) => new Intl.NumberFormat('id-ID', {minimumFractionDigits: d, maximumFractionDigits: d});
  const n0 = nf(0), n1 = nf(1), n2 = nf(2);
  const BLN = ['Jan', 'Feb', 'Mar', 'Apr', 'Mei', 'Jun', 'Jul', 'Agu', 'Sep', 'Okt', 'Nov', 'Des'];
  const BULAN = ['Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni', 'Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember'];
  const bad = (v) => v == null || v === '' || !isFinite(+v);
  const F = {
    rp: (v) => bad(v) ? '—' : (v < 0 ? '−Rp ' : 'Rp ') + n0.format(Math.abs(v)),
    rpM: (v) => bad(v) ? '—' : (v < 0 ? '−Rp ' : 'Rp ') + n2.format(Math.abs(v) / 1e9) + ' M',
    rpMabs: (v) => bad(v) ? '—' : 'Rp ' + n2.format(Math.abs(v) / 1e9) + ' M',
    num: (v) => bad(v) ? '—' : n0.format(v),
    pct: (v) => bad(v) ? '—' : n1.format(v * 100) + '%',
    pct0: (v) => bad(v) ? '—' : n0.format(v * 100) + '%',
    teks: (v) => v == null ? '—' : String(v),
    statusKecil: (v) => v === '-' || v == null ? 'belum ada data' : String(v).replace(/^[^ ]+ /, '').toLowerCase(),
    arah: (v) => v < 0 ? 'kurang' : 'lebih',
  };
  const lblS = (k) => k ? BLN[+k.slice(5, 7) - 1] + ' ' + k.slice(2, 4) : '—';
  const lblL = (k) => k ? BULAN[+k.slice(5, 7) - 1] + ' ' + k.slice(0, 4) : '—';
  const tgl = (s) => { if (!s) return '—'; const [y, m, d] = String(s).split('-'); return +d + ' ' + BULAN[+m - 1] + ' ' + y; };
  const css = (name) => getComputedStyle(document.documentElement).getPropertyValue(name).trim();

  // ---------- Penyimpanan (localStorage, dengan data bawaan dari folder data/) ----------
  const KEY_MASTER = 'angber.master.v1', KEY_PAKAI = 'angber.pemakaian.v1', KEY_PARAM = 'angber.param.v1';
  const clone = (x) => JSON.parse(JSON.stringify(x));
  const load = (key, fallback) => { try { const v = localStorage.getItem(key); return v ? JSON.parse(v) : fallback; } catch { return fallback; } };
  const save = (key, val) => { try { localStorage.setItem(key, JSON.stringify(val)); return true; } catch { return false; } };
  const drop = (key) => { try { localStorage.removeItem(key); } catch { /* abaikan */ } };
  const DEF_MASTER = window.DEFAULT_MASTER || {kontrak: [], tarif: []};
  const DEF_PAKAI = window.DEFAULT_PEMAKAIAN || {info: null, rows: []};

  const state = {
    master: load(KEY_MASTER, null) || clone(DEF_MASTER),
    pakai: load(KEY_PAKAI, null) || clone(DEF_PAKAI),
    param: Object.assign({kontrak: '', cutoff: ''}, load(KEY_PARAM, {})),
    hasil: null, editK: null, upload: null,
  };
  const simpanMaster = () => save(KEY_MASTER, state.master);
  const simpanParam = () => save(KEY_PARAM, state.param);

  // ---------- Pesan status ----------
  const pesan = (id, teks, jenis) => { const el = $(id); if (!el) return; el.textContent = teks || ''; el.className = 'ak-msg' + (jenis ? ' ' + jenis : ''); };

  // ---------- Unduh file ----------
  function unduh(nama, isi, tipe) {
    const url = URL.createObjectURL(new Blob([isi], {type: tipe}));
    const a = document.createElement('a'); a.href = url; a.download = nama; document.body.append(a); a.click(); a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 2000);
  }

  // =====================================================================
  //  MENU DASHBOARD
  // =====================================================================
  function hitungUlang() { state.hasil = H.hitungSemua(state.pakai.rows, state.master, state.param); }

  function renderDashboard() {
    const h = state.hasil, r = h && h.ringkasan;
    const k = h && h.kontrak;
    $('#kontrak-info').textContent = k
      ? `Sewa Alat & Angkutan Berat • No. Kontrak ${k.no_kontrak} • ${k.vendor || '—'} • ${k.pengguna_jasa || '—'} • Masa kontrak ${tgl(k.mulai)} – ${tgl(k.akhir)} (${H.nBulan(k)} bulan)`
      : 'Belum ada kontrak yang lengkap di master data. Isi di menu Master kontrak & tarif.';
    $$('[data-cut]').forEach((el) => { el.textContent = r && r.periode ? lblL(r.periode) : '—'; });
    $$('[data-k]').forEach((el) => {
      const v = r ? r[el.dataset.k] : null;
      el.textContent = r ? (F[el.dataset.fmt] || F.teks)(v) : '—';
      el.classList.remove('ak-good', 'ak-warn', 'ak-bad');
      if (!r) return;
      const c = el.dataset.cls;
      if (c === 'status' && r.status !== '-') el.classList.add(r.status.startsWith('✔') ? 'ak-good' : r.pct_proyeksi > 1 ? 'ak-bad' : 'ak-warn');
      if (c === 'sisa' && r.sisa < 0) el.classList.add('ak-bad');
      if (c === 'proyeksi' && r.pct_proyeksi > 1) el.classList.add('ak-bad');
    });
    $$('[data-bar]').forEach((el) => { el.style.width = r ? Math.min(100, Math.max(0, r[el.dataset.bar] * 100)) + '%' : '0'; });
    $('#peringatan-melebihi').hidden = !(r && r.pct_proyeksi > 1);
    const nt = h ? h.tanpaTarif.length : 0;
    $('#peringatan-tarif').hidden = !nt; $('#n-tanpa-tarif').textContent = F.num(nt);

    renderPilihan();
    donut($('#chart-donut'), r);
    chartBulanan($('#chart-bulanan'), h ? h.bulanan : []);
    chartKum($('#chart-kumulatif'), h ? h.bulanan : [], r);
    hbars($('#per-jenis'), h ? h.perJenis : [], 'jenis');
    hbars($('#per-fungsi'), h ? h.perFungsi : [], 'fungsi');
    tabelBulanan(h ? h.bulanan : []);
  }

  function renderPilihan() {
    const list = state.master.kontrak.filter(H.valid).sort((a, b) => String(b.mulai).localeCompare(String(a.mulai)));
    const aktif = H.pilihKontrak(list, '');
    const sel = $('#pilih-kontrak');
    sel.replaceChildren(new Option('Otomatis (kontrak terbaru)' + (aktif ? ' – ' + aktif.no_kontrak : ''), ''),
      ...list.map((k) => new Option(k.no_kontrak + ' – ' + (k.vendor || ''), String(k.no_kontrak))));
    sel.value = state.param.kontrak || ''; if (sel.selectedIndex < 0) sel.value = '';
    const b = state.hasil ? state.hasil.bulanan : [];
    const last = b.filter((x) => x.tagihan > 0).map((x) => x.periode).pop();
    const batas = state.param.cutoff && last && state.param.cutoff > last ? state.param.cutoff : last;
    const months = b.map((x) => x.periode).filter((m) => !batas || m <= batas).reverse();
    const sc = $('#pilih-cutoff');
    sc.replaceChildren(new Option('Otomatis (bulan tagihan terakhir)', ''), ...months.map((m) => new Option(lblL(m), m)));
    sc.value = state.param.cutoff || ''; if (sc.selectedIndex < 0) sc.value = '';
  }

  // ---------- Grafik ----------
  function tooltip(el) { return d3.select(el).append('div').attr('class', 'ak-tip').style('display', 'none'); }
  function tampilTip(tip, el, ev, W, lines, geser) {
    const [x, y] = d3.pointer(ev, el);
    tip.style('display', null).style('left', Math.max(0, Math.min(x + 12, W - (geser || 200))) + 'px').style('top', Math.max(0, y - 64) + 'px');
    tip.selectAll('*').remove();
    lines.forEach((t, i) => tip.append('div').attr('class', i === lines.length - 1 && lines.length > 1 ? 'm' : null).text(t));
  }

  function donut(el, r) {
    el.replaceChildren();
    if (!r) { el.textContent = 'Belum ada data.'; return; }
    const W = el.clientWidth || 300, S = Math.min(W, 240), rad = S / 2;
    const parts = [{k: 'Sudah ditagih', v: Math.max(0, r.total), c: css('--c0')}, {k: 'Sisa kontrak', v: Math.max(0, r.sisa), c: css('--chart-muted')}];
    const svg = d3.select(el).append('svg').attr('width', W).attr('height', S).attr('role', 'img')
      .attr('aria-label', 'Donat: sudah ditagih ' + F.rpM(parts[0].v) + ', sisa ' + F.rpM(parts[1].v));
    const g = svg.append('g').attr('transform', `translate(${W / 2},${S / 2})`);
    const tip = tooltip(el);
    g.selectAll('path').data(d3.pie().sort(null).value((d) => d.v)(parts)).join('path')
      .attr('d', d3.arc().innerRadius(rad * 0.62).outerRadius(rad - 2)).attr('fill', (d) => d.data.c).attr('stroke', css('--panel')).attr('stroke-width', 2)
      .on('pointermove', (ev, d) => tampilTip(tip, el, ev, W, [d.data.k, F.rp(d.data.v) + ' · ' + F.pct(r.nilai ? d.data.v / r.nilai : 0)], 180))
      .on('pointerleave', () => tip.style('display', 'none'));
    g.append('text').attr('text-anchor', 'middle').attr('dy', '0.1em').attr('fill', css('--fg')).style('font-family', 'var(--serif)').style('font-size', '26px').text(F.pct(r.terserap));
    g.append('text').attr('text-anchor', 'middle').attr('dy', '1.7em').attr('class', 'ak-axis').text('terserap');
  }

  function chartBulanan(el, bulanan) {
    el.replaceChildren();
    const rows = bulanan.filter((r) => r.tagihan != null).slice(-24);
    if (!rows.length) { el.textContent = 'Belum ada data tagihan.'; return; }
    const W = el.clientWidth || 600, H2 = 280, m = {t: 12, r: 8, b: 26, l: 44};
    const x = d3.scaleBand(rows.map((r) => r.periode), [m.l, W - m.r]).padding(0.22);
    const y = d3.scaleLinear([0, d3.max(rows, (r) => Math.max(r.tagihan, r.ideal)) * 1.08], [H2 - m.b, m.t]).nice();
    const svg = d3.select(el).append('svg').attr('width', W).attr('height', H2).attr('role', 'img')
      .attr('aria-label', 'Batang tagihan per bulan, ' + rows.length + ' bulan terakhir, dibanding garis rata-rata ideal per bulan');
    svg.append('g').attr('transform', `translate(${m.l},0)`).call(d3.axisLeft(y).ticks(5).tickSize(-(W - m.l - m.r)).tickFormat((v) => n2.format(v / 1e9))).call((g) => g.select('.domain').remove());
    const step = Math.max(1, Math.ceil(46 / x.step()));
    svg.append('g').attr('transform', `translate(0,${H2 - m.b})`).call(d3.axisBottom(x).tickValues(x.domain().filter((_, i) => (rows.length - 1 - i) % step === 0)).tickFormat(lblS).tickSizeOuter(0));
    svg.append('g').selectAll('rect').data(rows).join('rect').attr('x', (r) => x(r.periode)).attr('width', x.bandwidth())
      .attr('y', (r) => y(r.tagihan)).attr('height', (r) => y(0) - y(r.tagihan)).attr('rx', 2).attr('fill', (r) => r.cutoff ? css('--c1') : css('--c0'));
    svg.append('line').attr('x1', m.l).attr('x2', W - m.r).attr('y1', y(rows[0].ideal)).attr('y2', y(rows[0].ideal))
      .attr('stroke', css('--ref')).attr('stroke-width', 2).attr('stroke-dasharray', '6 4');
    const tip = tooltip(el);
    svg.append('g').selectAll('rect').data(rows).join('rect').attr('x', (r) => x(r.periode) - x.step() * x.paddingInner() / 2).attr('width', x.step())
      .attr('y', m.t).attr('height', H2 - m.b - m.t).attr('fill', 'transparent')
      .on('pointermove', (ev, r) => tampilTip(tip, el, ev, W, [lblL(r.periode), 'Tagihan ' + F.rp(r.tagihan), F.pct0(r.pct_ideal) + ' dari ideal · ' + r.status_bulan]))
      .on('pointerleave', () => tip.style('display', 'none'));
  }

  function chartKum(el, rows, r0) {
    el.replaceChildren();
    if (!rows.length || !r0) { el.textContent = 'Belum ada data.'; return; }
    const ci = rows.findIndex((r) => r.cutoff);
    const proy = rows.map((r, i) => (ci >= 0 && i >= ci) ? rows[ci].kumulatif + r0.rata12 * (i - ci) : null);
    const W = el.clientWidth || 600, H2 = 300, m = {t: 12, r: 10, b: 26, l: 44};
    const x = d3.scalePoint(rows.map((r) => r.periode), [m.l, W - m.r]);
    const ymax = d3.max([r0.nilai, d3.max(rows, (r) => r.kumulatif_ideal), d3.max(proy) || 0, d3.max(rows, (r) => r.kumulatif) || 0]) * 1.05;
    const y = d3.scaleLinear([0, ymax], [H2 - m.b, m.t]).nice();
    const svg = d3.select(el).append('svg').attr('width', W).attr('height', H2).attr('role', 'img')
      .attr('aria-label', 'Garis tagihan kumulatif dibanding ideal kumulatif dan proyeksi sampai akhir kontrak');
    svg.append('g').attr('transform', `translate(${m.l},0)`).call(d3.axisLeft(y).ticks(5).tickSize(-(W - m.l - m.r)).tickFormat((v) => n0.format(v / 1e9))).call((g) => g.select('.domain').remove());
    const step = Math.max(1, Math.ceil(52 / x.step()));
    svg.append('g').attr('transform', `translate(0,${H2 - m.b})`).call(d3.axisBottom(x).tickValues(x.domain().filter((_, i) => i % step === 0)).tickFormat(lblS).tickSizeOuter(0));
    svg.append('line').attr('x1', m.l).attr('x2', W - m.r).attr('y1', y(r0.nilai)).attr('y2', y(r0.nilai)).attr('stroke', css('--ref')).attr('stroke-width', 1.5).attr('stroke-dasharray', '6 4');
    const line = (acc) => d3.line().defined((r, i) => acc(r, i) != null).x((r) => x(r.periode)).y((r, i) => y(acc(r, i)));
    svg.append('path').datum(rows).attr('d', line((r) => r.kumulatif_ideal)).attr('fill', 'none').attr('stroke', css('--chart-muted')).attr('stroke-width', 2);
    svg.append('path').datum(rows).attr('d', line((r, i) => proy[i])).attr('fill', 'none').attr('stroke', css('--c1')).attr('stroke-width', 2).attr('stroke-dasharray', '4 3');
    svg.append('path').datum(rows).attr('d', line((r) => r.kumulatif)).attr('fill', 'none').attr('stroke', css('--c0')).attr('stroke-width', 2.5);
    const dot = svg.append('circle').attr('r', 4).attr('fill', css('--c0')).style('display', 'none');
    const tip = tooltip(el);
    svg.append('rect').attr('x', m.l).attr('width', W - m.l - m.r).attr('y', m.t).attr('height', H2 - m.b - m.t).attr('fill', 'transparent')
      .on('pointermove', (ev) => {
        const [px] = d3.pointer(ev, el);
        const i = Math.max(0, Math.min(rows.length - 1, Math.round((px - m.l) / x.step()))), r = rows[i];
        const yy = r.kumulatif != null ? r.kumulatif : proy[i];
        dot.style('display', yy == null ? 'none' : null).attr('cx', x(r.periode)).attr('cy', yy == null ? 0 : y(yy));
        const lines = [lblL(r.periode)];
        if (r.kumulatif != null) lines.push('Kumulatif ' + F.rp(r.kumulatif)); else if (proy[i] != null) lines.push('Proyeksi ' + F.rp(proy[i]));
        lines.push('Ideal ' + F.rp(r.kumulatif_ideal));
        tampilTip(tip, el, ev, W, lines, 220);
      })
      .on('pointerleave', () => { tip.style('display', 'none'); dot.style('display', 'none'); });
  }

  function hbars(el, rows, key) {
    el.replaceChildren();
    if (!rows.length) { el.textContent = 'Belum ada data.'; return; }
    const max = d3.max(rows, (r) => r.tagihan) || 1, tot = d3.sum(rows, (r) => r.tagihan);
    for (const r of rows) {
      const row = document.createElement('div'); row.className = 'ak-hrow';
      const a = document.createElement('span'); a.textContent = r[key];
      const v = document.createElement('span'); v.className = 'v'; v.textContent = F.rpM(r.tagihan) + ' · ' + F.pct0(tot ? r.tagihan / tot : 0);
      const b = document.createElement('div'); b.className = 'bar'; b.style.width = (r.tagihan / max * 100) + '%';
      row.append(a, v, b); el.append(row);
    }
  }

  function tabelBulanan(rows) {
    const tb = $('#tabel-bulanan'); tb.replaceChildren();
    for (const r of rows) {
      const tr = tb.insertRow(); if (r.cutoff) tr.className = 'cut'; else if (r.tagihan == null) tr.className = 'fut';
      const c = (t, num) => { const td = tr.insertCell(); td.textContent = t; if (num) td.className = 'num'; };
      c(lblL(r.periode)); c(F.num(r.tagihan), 1); c(F.num(r.ideal), 1); c(F.pct0(r.pct_ideal), 1); c(F.num(r.selisih), 1);
      c(F.num(r.kumulatif), 1); c(F.num(r.kumulatif_ideal), 1); c(F.pct(r.pct_terserap), 1); c(r.status_bulan); c(r.status_kumulatif);
    }
  }

  // =====================================================================
  //  MENU UPLOAD
  // =====================================================================
  function renderUploadInfo() {
    const i = state.pakai.info;
    $('#upload-info').textContent = i
      ? `Data saat ini dari ${i.file || '—'}, diunggah ${i.diunggah ? new Date(i.diunggah).toLocaleString('id-ID', {dateStyle: 'long', timeStyle: 'short'}) : '—'} — ${F.num(i.baris)} baris, ${lblL(i.periode_awal)} s/d ${lblL(i.periode_akhir)}.` +
        (load(KEY_PAKAI, null) ? ' (Tersimpan di browser ini.)' : ' (Data bawaan repo.)')
      : 'Belum ada data pemakaian.';
  }

  function renderPreview() {
    const el = $('#upload-preview'); el.replaceChildren();
    const u = state.upload;
    if (!u) { el.textContent = 'Belum ada file dipilih.'; return; }
    const rows = u.rows, bulan = [...new Set(rows.map((r) => r[0].slice(0, 7)))].sort();
    const jam = d3.sum(rows.filter((r) => r[4] === 'Per Jam'), (r) => r[5]), trip = d3.sum(rows.filter((r) => r[4] !== 'Per Jam'), (r) => r[5]);
    const ks = state.master.kontrak.filter(H.valid);
    const ada = new Set(state.master.tarif.map((t) => t.no_kontrak + '|' + t.jenis + '|' + t.range));
    const kurang = new Map(); let luar = 0;
    for (const r of rows) {
      const k = ks.find((x) => r[0] >= x.mulai && r[0] <= x.akhir);
      if (!k) { luar++; continue; }
      if (!ada.has(k.no_kontrak + '|' + r[3] + '|' + r[4])) { const key = r[3] + ' · ' + r[4]; kurang.set(key, (kurang.get(key) || 0) + 1); }
    }
    const dl = document.createElement('dl'); dl.className = 'ak-dl';
    const add = (a, b) => { const dt = document.createElement('dt'); dt.textContent = a; const dd = document.createElement('dd'); dd.textContent = b; dl.append(dt, dd); };
    add('File', u.nama);
    add('Baris timesheet crane', F.num(u.ts) + ' baris · ' + F.num(jam) + ' jam ditagih');
    add('Baris surat jalan angkutan', F.num(u.sj) + ' baris · ' + F.num(trip) + ' trip/unit');
    add('Periode', bulan.length ? lblL(bulan[0]) + ' – ' + lblL(bulan[bulan.length - 1]) + ' (' + bulan.length + ' bulan)' : '—');
    el.append(dl);
    const warn = (t) => { const p = document.createElement('p'); p.className = 'ak-msg err'; p.textContent = t; el.append(p); };
    if (u.lewat) warn('⚠ ' + F.num(u.lewat) + ' baris dilewati karena tanggalnya tidak terbaca.');
    if (luar) warn('⚠ ' + F.num(luar) + ' baris bertanggal di luar masa kontrak mana pun di master data, jadi tidak akan dihitung.');
    if (kurang.size) warn('⚠ Tarif belum ada di master untuk: ' + [...kurang].map(([k, n]) => k + ' (' + n + ' baris)').join('; ') + '. Baris ini baru dihitung setelah tarifnya ditambahkan.');
  }

  $('#u-file').addEventListener('change', async (e) => {
    const f = e.target.files && e.target.files[0];
    state.upload = null; $('#b-upload-simpan').disabled = true; renderPreview();
    if (!f) { pesan('#upload-msg', ''); return; }
    pesan('#upload-msg', 'Membaca file…');
    try {
      state.upload = await X.baca(f);
      if (!state.upload.rows.length) { state.upload = null; pesan('#upload-msg', 'Tidak ada baris pemakaian bertanggal di file ini.', 'err'); }
      else pesan('#upload-msg', 'File terbaca. Periksa pratinjau, lalu klik Simpan.', 'ok');
    } catch (err) { state.upload = null; pesan('#upload-msg', 'File tidak dapat dibaca: ' + (err && err.message), 'err'); }
    $('#b-upload-simpan').disabled = !state.upload; renderPreview();
  });

  $('#b-upload-simpan').addEventListener('click', () => {
    const u = state.upload; if (!u) return;
    const bulan = [...new Set(u.rows.map((r) => r[0].slice(0, 7)))].sort();
    const data = {info: {file: u.nama, diunggah: new Date().toISOString(), baris: u.rows.length, timesheet: u.ts, surat_jalan: u.sj, periode_awal: bulan[0], periode_akhir: bulan[bulan.length - 1]}, rows: u.rows};
    state.pakai = data;
    const ok = save(KEY_PAKAI, data);
    state.upload = null; $('#u-file').value = ''; $('#b-upload-simpan').disabled = true;
    state.param.cutoff = ''; simpanParam();
    hitungUlang(); renderDashboard(); renderUploadInfo(); renderPreview();
    pesan('#upload-msg', ok ? 'Data pemakaian tersimpan. Dashboard sudah memakai data dari file ini.' : 'Dashboard memakai data baru, tetapi browser menolak menyimpannya (penyimpanan penuh atau mode privat). Data akan hilang saat halaman ditutup.', ok ? 'ok' : 'err');
  });

  $('#b-unduh-pemakaian').addEventListener('click', () => {
    const isi = '// Data pemakaian: [tanggal, sumber, fungsi, jenis, range, qty]. Dibuat dari menu Upload.\nwindow.DEFAULT_PEMAKAIAN = ' +
      JSON.stringify(state.pakai).replace(/\],\[/g, '],\n[') + ';\n';
    unduh('pemakaian-awal.js', isi, 'text/javascript');
  });

  $('#b-reset-pemakaian').addEventListener('click', () => {
    drop(KEY_PAKAI); state.pakai = clone(DEF_PAKAI); state.param.cutoff = ''; simpanParam();
    hitungUlang(); renderDashboard(); renderUploadInfo();
    pesan('#upload-msg', 'Data pemakaian kembali ke data bawaan repo.', 'ok');
  });

  // =====================================================================
  //  MENU MASTER
  // =====================================================================
  const val = (id) => ($(id).value || '').trim();
  const current = () => state.master.kontrak.find((k) => String(k.no_kontrak) === state.editK) || null;

  function isiForm() {
    const k = current();
    $('#f-no').value = k ? k.no_kontrak : ''; $('#f-vendor').value = k ? k.vendor || '' : ''; $('#f-pengguna').value = k ? k.pengguna_jasa || '' : '';
    $('#f-judul').value = k ? k.judul || '' : ''; $('#f-nilai').value = k ? k.nilai : ''; $('#f-mulai').value = k ? k.mulai : ''; $('#f-akhir').value = k ? k.akhir : '';
    $('#b-hapus-kontrak-ya').hidden = true;
  }

  function renderMaster() {
    const list = state.master.kontrak.slice().sort((a, b) => String(b.mulai || '').localeCompare(String(a.mulai || '')));
    if (!state.editK || !list.some((k) => String(k.no_kontrak) === state.editK)) {
      const a = H.pilihKontrak(list, state.param.kontrak) || list[0]; state.editK = a ? String(a.no_kontrak) : null; isiForm();
    }
    const tb = $('#tabel-kontrak'); tb.replaceChildren();
    if (!list.length) { const td = tb.insertRow().insertCell(); td.colSpan = 5; td.textContent = 'Belum ada kontrak. Isi form lalu pilih “Simpan sebagai kontrak baru”.'; }
    for (const k of list) {
      const tr = tb.insertRow();
      [k.no_kontrak, k.vendor || '—', F.num(k.nilai), tgl(k.mulai), tgl(k.akhir)].forEach((t, i) => { const td = tr.insertCell(); td.textContent = t; if (i === 2) td.className = 'num'; });
    }
    const sel = $('#pilih-edit');
    sel.replaceChildren(...list.map((k) => new Option(k.no_kontrak + ' – ' + (k.vendor || ''), String(k.no_kontrak))));
    sel.value = state.editK || '';
    $('#edit-lbl').textContent = state.editK || '—';

    const tt = $('#tabel-tarif'); tt.replaceChildren();
    const tarif = state.master.tarif.filter((t) => String(t.no_kontrak) === state.editK)
      .sort((a, b) => String(a.jenis).localeCompare(String(b.jenis)) || String(a.range).localeCompare(String(b.range), undefined, {numeric: true}));
    if (!tarif.length) { const td = tt.insertRow().insertCell(); td.colSpan = 3; td.textContent = 'Belum ada tarif untuk kontrak ini.'; }
    for (const t of tarif) {
      const tr = tt.insertRow(); tr.className = 'pick';
      [t.jenis, t.range, F.num(t.tarif)].forEach((x, i) => { const td = tr.insertCell(); td.textContent = x; if (i === 2) td.className = 'num'; });
      tr.addEventListener('click', () => { $('#t-jenis').value = t.jenis; $('#t-range').value = t.range; $('#t-tarif').value = t.tarif; pesan('#tarif-msg', ''); });
    }
    const opts = (el, vals) => el.replaceChildren(...[...new Set(vals.filter(Boolean))].sort((a, b) => String(a).localeCompare(String(b), undefined, {numeric: true}))
      .map((v) => { const o = document.createElement('option'); o.value = v; return o; }));
    opts($('#list-jenis'), [...state.master.tarif.map((t) => t.jenis), ...state.pakai.rows.map((r) => r[3])]);
    opts($('#list-range'), [...state.master.tarif.map((t) => t.range), ...state.pakai.rows.map((r) => r[4]), 'Per Jam', 'Mobilisasi', 'Demobilisasi']);
  }

  const setelahUbahMaster = (id, teks) => {
    const ok = simpanMaster();
    hitungUlang(); renderDashboard(); renderMaster();
    pesan(id, ok ? teks : teks + ' (Peringatan: browser menolak menyimpan; perubahan hilang saat halaman ditutup.)', ok ? 'ok' : 'err');
  };

  $('#pilih-edit').addEventListener('change', (e) => { state.editK = e.target.value; isiForm(); pesan('#kontrak-msg', ''); pesan('#tarif-msg', ''); renderMaster(); });

  const bacaKontrak = () => ({no_kontrak: val('#f-no'), vendor: val('#f-vendor'), pengguna_jasa: val('#f-pengguna'), judul: val('#f-judul'), nilai: Number(val('#f-nilai')), mulai: val('#f-mulai'), akhir: val('#f-akhir')});
  const lengkap = (k) => k.no_kontrak && k.nilai > 0 && H.valid(k);

  $('#b-simpan-kontrak').addEventListener('click', () => {
    const k = bacaKontrak();
    if (!lengkap(k)) return pesan('#kontrak-msg', 'Lengkapi no. kontrak, nilai, tanggal mulai dan tanggal berakhir (berakhir harus setelah mulai).', 'err');
    if (state.editK && k.no_kontrak !== state.editK) return pesan('#kontrak-msg', 'No. kontrak berbeda dengan kontrak yang diubah. Untuk nomor baru, pakai “Simpan sebagai kontrak baru”.', 'err');
    const i = state.master.kontrak.findIndex((x) => String(x.no_kontrak) === k.no_kontrak);
    if (i >= 0) state.master.kontrak[i] = k; else state.master.kontrak.push(k);
    state.editK = k.no_kontrak;
    setelahUbahMaster('#kontrak-msg', 'Kontrak tersimpan.');
  });

  $('#b-kontrak-baru').addEventListener('click', () => {
    const k = bacaKontrak();
    if (!lengkap(k)) return pesan('#kontrak-msg', 'Lengkapi no. kontrak, nilai, tanggal mulai dan tanggal berakhir (berakhir harus setelah mulai).', 'err');
    if (state.master.kontrak.some((x) => String(x.no_kontrak) === k.no_kontrak)) return pesan('#kontrak-msg', 'No. kontrak itu sudah ada. Pilih kontrak tersebut untuk mengubahnya.', 'err');
    const asal = state.editK;
    state.master.kontrak.push(k);
    state.master.tarif.push(...state.master.tarif.filter((t) => String(t.no_kontrak) === asal).map((t) => ({...t, no_kontrak: k.no_kontrak})));
    state.editK = k.no_kontrak;
    setelahUbahMaster('#kontrak-msg', 'Kontrak baru tersimpan dan tarif kontrak sebelumnya sudah disalin. Sesuaikan tarifnya di sebelah.');
  });

  $('#b-hapus-kontrak').addEventListener('click', () => { $('#b-hapus-kontrak-ya').hidden = !current(); });
  $('#b-hapus-kontrak-ya').addEventListener('click', () => {
    const k = current(); if (!k) return;
    state.master.kontrak = state.master.kontrak.filter((x) => x !== k);
    state.master.tarif = state.master.tarif.filter((t) => String(t.no_kontrak) !== String(k.no_kontrak));
    if (state.param.kontrak === String(k.no_kontrak)) { state.param.kontrak = ''; state.param.cutoff = ''; simpanParam(); }
    state.editK = null;
    setelahUbahMaster('#kontrak-msg', 'Kontrak dan tarifnya sudah dihapus.');
    isiForm();
  });

  $('#b-simpan-tarif').addEventListener('click', () => {
    const jenis = val('#t-jenis'), range = val('#t-range'), tarifStr = val('#t-tarif'), tarif = Number(tarifStr);
    if (!state.editK || !jenis || !range || tarifStr === '' || !(tarif >= 0)) return pesan('#tarif-msg', 'Isi jenis, range/satuan dan tarif.', 'err');
    const i = state.master.tarif.findIndex((t) => String(t.no_kontrak) === state.editK && t.jenis === jenis && t.range === range);
    const row = {no_kontrak: state.editK, jenis, range, tarif, satuan: H.satuan(range)};
    if (i >= 0) state.master.tarif[i] = row; else state.master.tarif.push(row);
    setelahUbahMaster('#tarif-msg', 'Tarif tersimpan.');
  });

  $('#b-hapus-tarif').addEventListener('click', () => {
    const jenis = val('#t-jenis'), range = val('#t-range');
    const n = state.master.tarif.length;
    state.master.tarif = state.master.tarif.filter((t) => !(String(t.no_kontrak) === state.editK && t.jenis === jenis && t.range === range));
    if (state.master.tarif.length === n) return pesan('#tarif-msg', 'Tarif dengan jenis dan range itu tidak ditemukan.', 'err');
    setelahUbahMaster('#tarif-msg', 'Tarif dihapus.');
  });

  $('#b-unduh-master-js').addEventListener('click', () => unduh('master-default.js',
    '// Master data default: kontrak & tarif. Dibuat dari menu Master.\nwindow.DEFAULT_MASTER = ' + JSON.stringify(state.master, null, 1) + ';\n', 'text/javascript'));
  $('#b-unduh-master-json').addEventListener('click', () => unduh('master-angber.json', JSON.stringify(state.master, null, 2), 'application/json'));
  $('#i-master-json').addEventListener('change', async (e) => {
    const f = e.target.files && e.target.files[0]; if (!f) return;
    try {
      const m = JSON.parse(await f.text());
      if (!m || !Array.isArray(m.kontrak) || !Array.isArray(m.tarif)) throw new Error('format');
      state.master = {kontrak: m.kontrak, tarif: m.tarif}; state.editK = null;
      setelahUbahMaster('#master-msg', 'Master data diimpor dari ' + f.name + '.');
    } catch { pesan('#master-msg', 'File bukan cadangan master yang valid (harus berisi "kontrak" dan "tarif").', 'err'); }
    e.target.value = '';
  });
  $('#b-reset-master').addEventListener('click', () => {
    drop(KEY_MASTER); state.master = clone(DEF_MASTER); state.editK = null;
    hitungUlang(); renderDashboard(); renderMaster(); pesan('#master-msg', 'Master data kembali ke bawaan repo.', 'ok');
  });

  // =====================================================================
  //  MENU, PILIHAN & AWAL
  // =====================================================================
  const TABS = ['dashboard', 'upload', 'master'];
  function show(id) {
    if (!TABS.includes(id)) id = 'dashboard';
    TABS.forEach((t) => { $('#' + t).hidden = t !== id; });
    $$('.ak-tabs [data-tab]').forEach((b) => { b.classList.toggle('on', b.dataset.tab === id); b.setAttribute('aria-selected', String(b.dataset.tab === id)); });
    if (id === 'dashboard') renderDashboard();
    if (id === 'master') renderMaster();
    if (id === 'upload') { renderUploadInfo(); renderPreview(); }
  }
  $$('.ak-tabs [data-tab]').forEach((b) => b.addEventListener('click', () => { history.replaceState(null, '', '#' + b.dataset.tab); show(b.dataset.tab); }));
  window.addEventListener('hashchange', () => show(location.hash.slice(1)));
  window.addEventListener('beforeprint', () => show('dashboard'));

  $('#pilih-kontrak').addEventListener('change', (e) => { state.param.kontrak = e.target.value; state.param.cutoff = ''; simpanParam(); hitungUlang(); renderDashboard(); });
  $('#pilih-cutoff').addEventListener('change', (e) => { state.param.cutoff = e.target.value; simpanParam(); hitungUlang(); renderDashboard(); });

  let t;
  window.addEventListener('resize', () => { clearTimeout(t); t = setTimeout(() => { if (!$('#dashboard').hidden) renderDashboard(); }, 150); });

  hitungUlang();
  show(location.hash.slice(1));
})();
