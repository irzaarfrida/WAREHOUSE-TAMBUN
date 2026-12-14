/*
 * Riwayat Penerimaan POSTO — barang masuk ke W204 dari plant lain lewat PO Stock Transport Order.
 * Sumber: detail transaksi ZMB51 (sudah ada di website): mvt 101 (GR) & 102 (batal GR) di W204
 * dengan nomor PO berawalan 425 (PO STO). Dikelompokkan per No PO STO; status dibantu ME3M bila PO-nya ada.
 */
(function (root) {
  'use strict';
  var BLN = ['Jan', 'Feb', 'Mar', 'Apr', 'Mei', 'Jun', 'Jul', 'Agu', 'Sep', 'Okt', 'Nov', 'Des'];
  var PREFIX = '425', HOME = 'W204';

  root.PostoModule = function (ctx) {
    var S = ctx.S, esc = ctx.esc;
    var nf0 = new Intl.NumberFormat('id-ID', { maximumFractionDigits: 0 });
    var nf2 = new Intl.NumberFormat('id-ID', { maximumFractionDigits: 2 });
    var ui = { q: '', y: '', st: '', open: {}, limit: 100 };
    var cache = { det: null, list: null };

    function fd(s) { if (!s) return '—'; var p = s.split('-'); return +p[2] + ' ' + BLN[+p[1] - 1] + ' ' + p[0]; }
    function q(n) { return n == null ? '—' : Math.abs(n - Math.round(n)) > 1e-9 ? nf2.format(n) : nf0.format(n); }
    function rpShort(n) { return Math.abs(n) >= 1e9 ? 'Rp ' + nf2.format(n / 1e9) + ' M' : Math.abs(n) >= 1e6 ? 'Rp ' + nf2.format(n / 1e6) + ' jt' : 'Rp ' + nf0.format(n); }
    function descOf(m) {
      var o = S.idx && S.idx.mats && S.idx.mats.get(m);
      if (o && o.d) return { d: o.d, u: o.u || '' };
      var a = S.ds && S.ds.mb51 && S.ds.mb51.agg && S.ds.mb51.agg[m];
      return a ? { d: a.d || '', u: a.u || '' } : { d: '', u: '' };
    }

    // det.m[mat] = [[tgl, plant, sloc, mvt, qty, nilai, mat.doc, reservasi, header text, user, PO, reference], ...]
    function build(det) {
      if (cache.det === det && cache.list) return cache.list;
      var by = {};
      Object.keys(det.m || {}).forEach(function (m) {
        det.m[m].forEach(function (r) {
          var mv = +r[3], po = String(r[10] || '').trim();
          if (r[1] !== HOME || (mv !== 101 && mv !== 102) || po.indexOf(PREFIX) !== 0) return;
          var g = by[po] || (by[po] = { po: po, rows: [], first: null, last: null });
          g.rows.push({ date: r[0], sloc: r[2], mv: mv, m: m, qty: +r[4] || 0, val: +r[5] || 0, doc: r[6] || '', txt: r[8] || '', user: r[9] || '', ref: r[11] || '' });
          if (!g.first || r[0] < g.first) g.first = r[0];
          if (!g.last || r[0] > g.last) g.last = r[0];
        });
      });
      // PO outstanding dari ME3M (bila PO STO-nya ikut tertarik)
      var poOpen = {};
      ((S.ds && S.ds.oa && S.ds.oa.pos) || []).forEach(function (x) {
        if (String(x.po || '').indexOf(PREFIX) !== 0) return;
        var o = poOpen[x.po] || (poOpen[x.po] = { qty: 0, open: 0 });
        o.qty += x.qty || 0; o.open += x.open || 0;
      });
      var list = Object.keys(by).map(function (po) {
        var g = by[po], items = {}, docs = {}, users = {}, txts = {};
        g.rows.sort(function (a, b) { return a.date < b.date ? -1 : a.date > b.date ? 1 : 0; });
        g.rows.forEach(function (r) {
          var it = items[r.m] || (items[r.m] = { m: r.m, qty: 0, val: 0, gr: 0, rev: 0, dates: [] });
          it.qty += r.qty; it.val += r.val;
          if (r.mv === 101) { it.gr += r.qty; if (it.dates.indexOf(r.date) < 0) it.dates.push(r.date); } else it.rev += r.qty;
          if (r.doc) docs[r.doc] = 1; if (r.user) users[r.user] = 1; if (r.txt) txts[r.txt] = 1;
        });
        var arr = Object.keys(items).map(function (k) { var it = items[k], d = descOf(k); it.d = d.d; it.u = d.u; return it; });
        var qty = arr.reduce(function (a, x) { return a + x.qty; }, 0), val = arr.reduce(function (a, x) { return a + x.val; }, 0);
        var hasRev = g.rows.some(function (r) { return r.mv === 102; }), po2 = poOpen[po];
        var st = Math.abs(qty) < 1e-9 && hasRev ? 'batal' : po2 && po2.open > 0 ? 'sebagian' : hasRev ? 'koreksi' : 'diterima';
        return { po: po, first: g.first, last: g.last, items: arr, nItem: arr.filter(function (x) { return Math.abs(x.qty) > 1e-9; }).length || arr.length,
          qty: qty, val: val, docs: Object.keys(docs), users: Object.keys(users), txt: Object.keys(txts).join(' · '), st: st, open: po2 ? po2.open : null, rows: g.rows };
      });
      list.sort(function (a, b) { return a.last < b.last ? 1 : a.last > b.last ? -1 : (a.po < b.po ? 1 : -1); });
      cache = { det: det, list: list };
      return list;
    }

    var ST = { diterima: ['ok', 'Diterima'], sebagian: ['warn', 'Sebagian diterima'], koreksi: ['info', 'Diterima (ada koreksi 102)'], batal: ['bad', 'Dibatalkan (102)'] };
    function badge(x) { var s = ST[x.st]; return '<span class="badge ' + s[0] + '">' + s[1] + (x.st === 'sebagian' && x.open != null ? ' · sisa ' + q(x.open) : '') + '</span>'; }

    function filtered(list) {
      var toks = ui.q.toLowerCase().split(/\s+/).filter(Boolean);
      return list.filter(function (x) {
        if (ui.y && x.last.slice(0, 4) !== ui.y && x.first.slice(0, 4) !== ui.y) return false;
        if (ui.st && x.st !== ui.st) return false;
        if (!toks.length) return true;
        var hay = (x.po + ' ' + x.docs.join(' ') + ' ' + x.users.join(' ') + ' ' + x.txt + ' ' + x.items.map(function (i) { return i.m + ' ' + i.d; }).join(' ')).toLowerCase();
        return toks.every(function (t) { return hay.indexOf(t) >= 0; });
      });
    }

    function kpi(k, v, s) { return '<div class="kpi"><div class="k">' + k + '</div><div class="v">' + v + '</div><div class="s">' + s + '</div></div>'; }

    function draw(view, list, det) {
      var rows = filtered(list), now = new Date(), ym = now.getFullYear() + '-' + ('0' + (now.getMonth() + 1)).slice(-2);
      var yrs = {}; list.forEach(function (x) { yrs[x.last.slice(0, 4)] = 1; });
      var mats = {}; rows.forEach(function (x) { x.items.forEach(function (i) { mats[i.m] = 1; }); });
      var tv = rows.reduce(function (a, x) { return a + (x.st === 'batal' ? 0 : x.val); }, 0);
      var thisM = list.filter(function (x) { return x.last.slice(0, 7) === ym && x.st !== 'batal'; });
      var span = rows.length ? fd(rows[rows.length - 1].first) + ' – ' + fd(rows[0].last) : '—';
      var html = '<div class="kpis" style="margin-bottom:14px">' +
        kpi('Dokumen PO STO', nf0.format(rows.length), span) +
        kpi('Item material', nf0.format(rows.reduce(function (a, x) { return a + x.nItem; }, 0)), 'dari ' + nf0.format(Object.keys(mats).length) + ' KIMAP') +
        kpi('Nilai diterima', rpShort(tv), 'amount in LC (101 − 102)') +
        kpi('Bulan ini', nf0.format(thisM.length), 'dokumen · ' + rpShort(thisM.reduce(function (a, x) { return a + x.val; }, 0))) + '</div>';
      html += '<div class="card card-pad"><div class="toolbar" style="margin-bottom:10px;flex-wrap:wrap;gap:8px">' +
        '<input class="input sm" id="psQ" placeholder="Cari No PO STO / KIMAP / deskripsi / user…" value="' + esc(ui.q) + '" style="flex:1;min-width:240px">' +
        '<select class="select sm" id="psY"><option value="">Semua tahun</option>' + Object.keys(yrs).sort().reverse().map(function (y) { return '<option' + (ui.y === y ? ' selected' : '') + '>' + y + '</option>'; }).join('') + '</select>' +
        '<select class="select sm" id="psSt"><option value="">Semua status</option>' + Object.keys(ST).map(function (k) { return '<option value="' + k + '"' + (ui.st === k ? ' selected' : '') + '>' + ST[k][1] + '</option>'; }).join('') + '</select>' +
        '<button class="btn sm" id="psXls">⬇ Export Excel</button></div>' +
        '<div class="small muted" style="margin-bottom:8px">' + nf0.format(rows.length) + ' dokumen · terbaru di atas · klik baris untuk rincian item. Data ZMB51 ' + HOME + ' s/d <b>' + fd(det.max) + '</b>.</div>';
      if (!rows.length) html += '<div class="empty" style="padding:30px 10px;text-align:center"><h3>Belum ada penerimaan POSTO</h3><p class="muted small">Tidak ada transaksi mvt 101 di ' + HOME + ' dengan No PO berawalan ' + PREFIX + (ui.q || ui.y || ui.st ? ' untuk filter ini' : '') + '.</p></div>';
      else html += '<div class="table-wrap"><table class="grid"><thead><tr><th>Tgl terima</th><th>No PO STO</th><th>Mat. Doc</th><th class="num">Item</th><th class="num">Qty total</th><th class="num">Nilai (Rp)</th><th>Diterima oleh</th><th>Keterangan</th><th>Status</th></tr></thead><tbody>' +
        rows.slice(0, ui.limit).map(function (x) {
          var op = !!ui.open[x.po];
          return '<tr class="click" data-ps="' + esc(x.po) + '"><td>' + fd(x.last) + (x.first !== x.last ? '<div class="small muted">mulai ' + fd(x.first) + '</div>' : '') + '</td><td class="mono"><b>' + esc(x.po) + '</b></td><td class="mono small">' + esc(x.docs.slice(0, 2).join(', ')) + (x.docs.length > 2 ? ' +' + (x.docs.length - 2) : '') + '</td>' +
            '<td class="num">' + x.nItem + '</td><td class="num">' + q(x.qty) + '</td><td class="num">' + nf0.format(Math.round(x.val)) + '</td><td class="small">' + esc(x.users.join(', ') || '—') + '</td><td class="small">' + esc(x.txt || '—') + '</td><td>' + badge(x) + '</td></tr>' +
            (op ? '<tr class="ps-sub"><td></td><td colspan="8"><table class="grid"><thead><tr><th>KIMAP</th><th>Deskripsi</th><th class="num">Qty</th><th>Sat</th><th class="num">Nilai (Rp)</th><th>Tgl GR (101)</th><th>Transaksi</th></tr></thead><tbody>' +
              x.items.map(function (i) {
                return '<tr><td class="mono"><a href="#/rop-cek/' + encodeURIComponent(i.m) + '">' + esc(i.m) + '</a></td><td>' + esc(i.d || '—') + '</td><td class="num">' + q(i.qty) + '</td><td>' + esc(i.u) + '</td><td class="num">' + nf0.format(Math.round(i.val)) + '</td><td class="small">' + i.dates.map(fd).join(', ') + '</td><td class="small">' +
                  x.rows.filter(function (r) { return r.m === i.m; }).map(function (r) { return '<span class="mono">' + r.mv + '</span> ' + q(r.qty) + (r.doc ? ' · ' + esc(r.doc) : '') + (r.sloc ? ' · ' + esc(r.sloc) : ''); }).join('<br>') + '</td></tr>';
              }).join('') + '</tbody></table></td></tr>' : '');
        }).join('') + '</tbody></table></div>' +
        (rows.length > ui.limit ? '<div style="text-align:center;margin-top:10px"><button class="btn sm" id="psMore">Tampilkan lebih banyak (' + (rows.length - ui.limit) + ' lagi)</button></div>' : '');
      html += '<div class="small muted" style="margin-top:10px">Sumber: detail transaksi ZMB51 plant ' + HOME + ' — movement type <b>101</b> (penerimaan) dikurangi <b>102</b> (batal penerimaan) dengan No PO berawalan <b>' + PREFIX + '</b> (PO STO). Status "Sebagian diterima" muncul bila PO STO tersebut ada di data ME3M dan masih punya qty outstanding.</div></div>';
      view.innerHTML = html;
      bind(view, list, det);
    }
    function bind(view, list, det) {
      var t; var qi = view.querySelector('#psQ');
      if (qi) qi.addEventListener('input', function () { clearTimeout(t); t = setTimeout(function () { ui.q = qi.value; ui.limit = 100; draw(view, list, det); var n = view.querySelector('#psQ'); n.focus(); n.setSelectionRange(n.value.length, n.value.length); }, 200); });
      var y = view.querySelector('#psY'); if (y) y.addEventListener('change', function () { ui.y = y.value; draw(view, list, det); });
      var s = view.querySelector('#psSt'); if (s) s.addEventListener('change', function () { ui.st = s.value; draw(view, list, det); });
      var mo = view.querySelector('#psMore'); if (mo) mo.addEventListener('click', function () { ui.limit += 100; draw(view, list, det); });
      view.querySelectorAll('tr[data-ps]').forEach(function (tr) { tr.addEventListener('click', function () { var po = tr.getAttribute('data-ps'); ui.open[po] = !ui.open[po]; draw(view, list, det); }); });
      var x = view.querySelector('#psXls'); if (x) x.addEventListener('click', function () { exportXls(filtered(list)); });
    }
    function exportXls(rows) {
      var X = root.XLSX; if (!X) { ctx.toast('Library Excel belum termuat', true); return; }
      var out = [];
      rows.forEach(function (x) {
        x.rows.forEach(function (r) {
          var d = descOf(r.m);
          out.push({ 'No PO STO': x.po, 'Tgl posting': r.date, 'Mvt': r.mv, 'Material Doc': r.doc, 'KIMAP': r.m, 'Deskripsi': d.d, 'Qty': r.qty, 'Sat': d.u, 'Nilai (Rp)': r.val, 'Sloc': r.sloc, 'User': r.user, 'Header text': r.txt, 'Status PO': ST[x.st][1] });
        });
      });
      var wb = X.utils.book_new(), ws = X.utils.json_to_sheet(out);
      ws['!cols'] = [12, 11, 6, 13, 15, 45, 8, 6, 14, 6, 12, 30, 22].map(function (w) { return { wch: w }; });
      X.utils.book_append_sheet(wb, ws, 'Penerimaan POSTO');
      X.writeFile(wb, 'Riwayat_Penerimaan_POSTO_' + HOME + '_' + new Date().toISOString().slice(0, 10) + '.xlsx');
    }

    async function render(view) {
      view.innerHTML = '<div class="card empty"><div class="ico">⏳</div><h3>Memuat detail transaksi ZMB51…</h3></div>';
      var det = null;
      try { det = await ctx.loadDet(); } catch (e) { view.innerHTML = '<div class="card empty"><h3>Gagal memuat data</h3><p>' + esc(e.message) + '</p></div>'; return; }
      if (ctx.route() !== 'terima-posto') return;
      if (!det || !det.m) { view.innerHTML = '<div class="card empty"><h3>Detail transaksi ZMB51 belum ada</h3><p>Upload file <b>ZMB51 ' + HOME + '</b> di menu <a href="#/data">Upload Database</a>. Penerimaan POSTO dibaca dari transaksi mvt 101 dengan No PO berawalan ' + PREFIX + '.</p></div>'; return; }
      draw(view, build(det), det);
    }
    return { render: render };
  };
})(this);
