/*
 * Re-Order Point W204 — versi web dari "Dashboard_ROP_Material_W204.xlsx".
 * - Material rutin W204 (fast moving tier 1/2): Safety Stock, ROP/Min, Max, status KRITIS / RE-ORDER / MENUNGGU PO / AMAN,
 *   qty to be order (dibatasi sisa nilai kontrak), opsi STO dari W201/W202.
 * - Material stok bersama Zona 7 (OCTG & chemical, master dari file Excel): PERLU PENGADAAN / BISA STO / MENUNGGU PO / CUKUP.
 * Sumber data (semua sudah ada di website): ZMB52 (stok W204/W201/W202), ZMB51 W204 (pemakaian), ME3M (PO outstanding & kontrak),
 * List Kontrak Zona 7 & ZEN Tools (delivery time, sisa nilai, masa berlaku).
 */
(function (root) {
  'use strict';
  var BLN = ['Jan', 'Feb', 'Mar', 'Apr', 'Mei', 'Jun', 'Jul', 'Agu', 'Sep', 'Okt', 'Nov', 'Des'];

  var DEFAULT_P = {
    sf: 1.65,        // safety factor (≈ service level 95%)
    op: 5,           // waktu order point (HK)
    hk: 21,          // hari kerja per bulan
    maxM: 3,         // Max = ROP + n bulan pemakaian
    dtDef: 30,       // delivery time default bila tanpa kontrak (HK)
    dtSB: 45,        // delivery time default pengadaan stok bersama (HK)
    ltSTO: 7,        // lead time STO antar plant (HK) — info
    home: 'W204', p2: 'W201', p3: 'W202',
    histStart: 2021  // tahun awal data histori
  };

  // ---------- util tanggal (semantik EDATE Excel) ----------
  function ymd(y, m, d) { return y + '-' + (m < 10 ? '0' : '') + m + '-' + (d < 10 ? '0' : '') + d; }
  function dim(y, m) { return new Date(Date.UTC(y, m, 0)).getUTCDate(); }
  function edate(s, n) {
    var y = +s.slice(0, 4), m = +s.slice(5, 7) + n, d = +s.slice(8, 10);
    while (m < 1) { m += 12; y--; }
    while (m > 12) { m -= 12; y++; }
    return ymd(y, m, Math.min(d, dim(y, m)));
  }
  function addDays(s, n) { var t = new Date(s + 'T00:00:00Z'); t.setUTCDate(t.getUTCDate() + n); return t.toISOString().slice(0, 10); }
  function daysBetween(a, b) { return Math.round((new Date(b + 'T00:00:00Z') - new Date(a + 'T00:00:00Z')) / 864e5); }
  function stdev(a) {
    var n = a.length; if (n < 2) return 0;
    var m = a.reduce(function (s, x) { return s + x; }, 0) / n;
    return Math.sqrt(a.reduce(function (s, x) { return s + (x - m) * (x - m); }, 0) / (n - 1));
  }
  function roundup(x) { return x > 0 ? Math.ceil(x - 1e-9) : Math.floor(x + 1e-9); }

  /*
   * input = {
   *   gi:    { mat: { 'yyyy-mm-dd': qty } }            — pengeluaran W204 (sudah digabung padanan KIMAP)
   *   stock: { mat: { W204: q, W201: q, W202: q } }     — stok unrestricted
   *   info:  { mat: { d, u, map } }                      — deskripsi, satuan, harga rata-rata MB52
   *   pos:   [ { po, item, m, date, qty, open, price, vendor, oa } ] — PO W204
   *   contract: function (mat) -> { oa, vendor, dt, sisa, ve, price, title } | null
   *   res:   { mat: qty }                                — reservasi open (opsional)
   *   sb:    { mat: [kelompok, plantBerlaku, dt, harga] } — master stok bersama
   *   year:  tahun dashboard (opsional)
   * }
   */
  function compute(input, P0) {
    var P = Object.assign({}, DEFAULT_P, P0 || {});
    var gi = input.gi || {}, stock = input.stock || {}, info = input.info || {}, sb = input.sb || {}, res = input.res || {};
    // cut-off = tanggal pengeluaran terakhir
    var cut = null;
    Object.keys(gi).forEach(function (m) { Object.keys(gi[m]).forEach(function (d) { if (!cut || d > cut) cut = d; }); });
    if (!cut) return null;
    var Y = P.year || (+cut.slice(5, 7) >= 10 ? +cut.slice(0, 4) + 1 : +cut.slice(0, 4));
    // 24 periode bergulir s.d. cut-off & 24 bulan statis (Jan Y-2 .. Des Y-1)
    var roll = [];
    for (var k = 1; k <= 24; k++) roll.push([addDays(edate(cut, -(25 - k)), 1), edate(cut, -(24 - k))]);
    var stat = [];
    for (var j = 0; j < 24; j++) { var yy = Y - 2 + Math.floor(j / 12), mm = j % 12 + 1; stat.push([ymd(yy, mm, 1), ymd(yy, mm, dim(yy, mm))]); }
    function buckets(series, per) {
      var out = per.map(function () { return 0; });
      Object.keys(series || {}).forEach(function (d) {
        var q = series[d];
        for (var i = 0; i < per.length; i++) if (d >= per[i][0] && d <= per[i][1]) { out[i] += q; break; }
      });
      return out;
    }
    // PO outstanding per material
    var poOut = {}, poList = {};
    (input.pos || []).forEach(function (x) {
      (poList[x.m] = poList[x.m] || []).push(x);
      if (x.open > 0) poOut[x.m] = (poOut[x.m] || 0) + x.open;
    });
    Object.keys(poList).forEach(function (m) { poList[m].sort(function (a, b) { return (b.date || '').localeCompare(a.date || '') || (b.po + b.item).localeCompare(a.po + a.item); }); });

    var mats = {};
    function addM(m) { mats[m] = 1; }
    Object.keys(stock).forEach(function (m) { if ((stock[m][P.home] || 0) > 0) addM(m); });
    Object.keys(gi).forEach(function (m) { if (Object.keys(gi[m]).some(function (d) { return d >= P.histStart + '-01-01'; })) addM(m); });
    Object.keys(poList).forEach(function (m) { if (poList[m].some(function (x) { return (x.date || '') >= P.histStart + '-01-01'; })) addM(m); });
    Object.keys(sb).forEach(addM);

    var rutin = [], sbl = [], byM = {};
    Object.keys(mats).forEach(function (m) {
      var inf = info[m] || {}, st = stock[m] || {}, series = gi[m] || {};
      var bR = buckets(series, roll), bS = buckets(series, stat);
      var sumR = bR.reduce(function (a, b) { return a + b; }, 0), sumS = bS.reduce(function (a, b) { return a + b; }, 0);
      var avgR = sumR / 24, avgS = sumS / 24, sdR = stdev(bR), sdS = stdev(bS);
      var basis = avgR > avgS ? 'BERJALAN' : 'STATIS';
      var dates = Object.keys(series).filter(function (d) { return series[d] > 0; }).sort();
      var last = dates.length ? dates[dates.length - 1] : null;
      var yrQ = function (y) { var t = 0; Object.keys(series).forEach(function (d) { if (+d.slice(0, 4) === y) t += series[d]; }); return t; };
      var qA = yrQ(Y - 2), qB = yrQ(Y - 1);
      var tier = qA > 0 && qB > 0 ? 'TIER 1' : (qA > 0 || qB > 0) ? 'TIER 2' : '';
      var ct = input.contract ? input.contract(m) : null;
      var lastPO = (poList[m] || [])[0] || null;
      var U = st[P.home] || 0, V = res[m] || 0, W = U - V;
      var AO = poOut[m] || 0, AT = W + AO;
      var w201 = st[P.p2] || 0, w202 = st[P.p3] || 0;
      var price = ct && ct.price > 0 ? ct.price : (inf.map > 0 ? inf.map : (lastPO && lastPO.price) || 0);
      var r = {
        m: m, d: inf.d || (lastPO && lastPO.d) || '', u: inf.u || (lastPO && lastPO.u) || '',
        bR: bR, bS: bS, avgR: avgR, avgS: avgS, sdR: sdR, sdS: sdS, basis: basis, last: last, daysSince: last ? daysBetween(last, cut) : null,
        qA: qA, qB: qB, tier: tier, stock: U, res: V, avail: W, poOut: AO, availPO: AT, w201: w201, w202: w202,
        oa: ct ? ct.oa : (lastPO ? lastPO.oa || '' : ''), vendor: ct ? ct.vendor : (lastPO ? lastPO.vendor : ''), contract: ct,
        sisa: ct && ct.sisa != null ? ct.sisa : null, sisaHari: ct && ct.ve ? daysBetween(cut, ct.ve) : null, price: price,
        pos: poList[m] || [], nPoOpen: (poList[m] || []).filter(function (x) { return x.open > 0; }).length
      };
      var isSB = !!sb[m];
      if (isSB) {
        var ms = sb[m];
        r.group = ms[0]; r.plantK = ms[1];
        var U2 = Math.max(avgS, avgR), V2 = r.basis === 'BERJALAN' ? sdR : sdS;
        var dt = ms[2] > 0 ? ms[2] : P.dtSB;
        var Wlt = dt + P.op, X = U2 / P.hk * Wlt, Yss = P.sf * V2 * Math.sqrt(Wlt / P.hk);
        var Z = roundup(Yss + X), AA = roundup(Z + U2 * P.maxM);
        if (!(r.price > 0) && ms[3] > 0) r.price = ms[3];
        var stS = U2 === 0 ? 'TIDAK DIPAKAI' : W >= Z ? 'CUKUP' : AT >= Z ? 'MENUNGGU PO' : Math.max(w201, w202) > 0 ? 'BISA STO' : 'PERLU PENGADAAN';
        var sto = stS === 'BISA STO' ? Math.min(Math.max(0, AA - AT), Math.max(w201, w202)) : 0;
        var proc = stS === 'BISA STO' || stS === 'PERLU PENGADAAN' ? Math.max(0, AA - AT - sto) : 0;
        Object.assign(r, { sb: true, avg: U2, sd: V2, dt: dt, lt: Wlt, ltStock: X, ss: Yss, rop: Z, max: AA, status: stS, stoQty: sto,
          stoFrom: stS === 'BISA STO' ? (w201 >= w202 ? P.p2 : P.p3) : '', procQty: proc, procVal: proc * (r.price || 0) });
        var n2 = [];
        if (proc > 0) n2.push(sto > 0 ? 'Stok ' + P.p2 + '/' + P.p3 + ' hanya cukup sebagian – sisa via pengadaan' : 'Stok ' + P.p2 + '/' + P.p3 + ' kosong – perlu pengadaan via kontrak');
        if (proc > 0 && !r.oa) n2.push('Belum ada kontrak');
        if (proc > 0 && r.sisaHari != null && r.sisaHari < 0) n2.push('Kontrak sudah berakhir');
        if (proc > 0 && r.sisa != null && r.sisa < r.procVal) n2.push('Sisa nilai kontrak tidak cukup');
        r.notes = n2;
        sbl.push(r);
      }
      // perhitungan rutin (juga untuk material stok bersama — ditampilkan sebagai info di Cek Material)
      var G = (basis === 'BERJALAN' ? sumR : sumS) / 24, H = basis === 'BERJALAN' ? sdR : sdS;
      var M = ct && ct.dt > 0 ? ct.dt : P.dtDef, N = M + P.op, O = G / P.hk, Pq = O * N, Q = H * Math.sqrt(N / P.hk), R = P.sf * Q;
      var S = roundup(R + Pq), T = roundup(S + G * P.maxM);
      var status = isSB ? 'STOK BERSAMA' : !tier ? '' : W >= S ? 'AMAN' : AT >= S ? 'MENUNGGU PO' : W < R ? 'KRITIS' : 'RE-ORDER';
      var AI = status === 'KRITIS' || status === 'RE-ORDER' ? Math.max(0, T - AT) : 0;
      var AJ = r.sisa != null && r.price > 0 ? Math.floor(r.sisa / r.price) : null;
      var AK = AJ == null ? AI : Math.min(AI, Math.max(0, AJ));
      var r2 = {
        total: basis === 'BERJALAN' ? sumR : sumS, rAvg: G, rSd: H, nMonths: (basis === 'BERJALAN' ? bR : bS).filter(function (x) { return x > 0; }).length,
        rDt: M, rLt: N, rLtStock: Pq, rSs: R, rRop: S, rMax: T, rStatus: status, qtySaran: AI, qtyKontrak: AJ, qtyOrder: AK, valOrder: AK * (r.price || 0)
      };
      Object.assign(r, r2);
      if (!isSB) { r.ss = R; r.rop = S; r.max = T; r.avg = G; r.sd = H; r.dt = M; r.lt = N; r.ltStock = Pq; r.status = status; }
      r.sto = (status === 'KRITIS' || status === 'RE-ORDER') && Math.max(w201, w202) > 0;
      r.stoFromR = r.sto ? (w201 >= w202 ? P.p2 : P.p3) : '';
      var nt = r.notes && isSB ? r.notes : [];
      if (!isSB) {
        if (!ct) nt.push('Belum ada kontrak yang berlaku untuk ' + P.home + ' (supplier/OA dari PO terakhir, DT default)');
        if (r.sisaHari != null && r.sisaHari < 0) nt.push('Kontrak sudah berakhir');
        else if (r.sisaHari != null && r.sisaHari < M * 7 / 5) nt.push('Sisa waktu kontrak < delivery time');
        if (AI > 0 && AJ != null && AJ < AI) nt.push('Sisa nilai kontrak tidak cukup untuk qty saran');
        if (!tier) nt.push('Bukan fast moving – tidak masuk notifikasi');
        if ((status === 'KRITIS' || status === 'RE-ORDER') && AO > 0) nt.push('Ada PO outstanding tapi belum cukup mencapai ROP');
      }
      r.notes = nt;
      if (!isSB) rutin.push(r);
      byM[m] = r;
    });
    var ORD = { 'KRITIS': 1, 'RE-ORDER': 2, 'MENUNGGU PO': 3, 'AMAN': 4, '': 9 };
    rutin.sort(function (a, b) { return (ORD[a.status] || 9) - (ORD[b.status] || 9) || a.m.localeCompare(b.m); });
    var ORD2 = { 'PERLU PENGADAAN': 1, 'BISA STO': 2, 'MENUNGGU PO': 3, 'CUKUP': 4, 'TIDAK DIPAKAI': 5 };
    sbl.sort(function (a, b) { return (ORD2[a.status] || 9) - (ORD2[b.status] || 9) || a.m.localeCompare(b.m); });
    var cnt = function (arr, s) { return arr.filter(function (x) { return x.status === s; }).length; };
    return {
      P: P, cut: cut, year: Y, roll: roll, stat: stat, rutin: rutin, sb: sbl, byM: byM,
      sum: {
        kritis: cnt(rutin, 'KRITIS'), reorder: cnt(rutin, 'RE-ORDER'), menunggu: cnt(rutin, 'MENUNGGU PO'), aman: cnt(rutin, 'AMAN'),
        nonFM: cnt(rutin, ''), sbPerlu: cnt(sbl, 'PERLU PENGADAAN'), sbSto: cnt(sbl, 'BISA STO'), sbMenunggu: cnt(sbl, 'MENUNGGU PO'), sbCukup: cnt(sbl, 'CUKUP'),
        sto: rutin.filter(function (x) { return x.sto; }).length + cnt(sbl, 'BISA STO'),
        valOrder: rutin.reduce(function (a, x) { return a + (x.status === 'KRITIS' || x.status === 'RE-ORDER' ? x.valOrder : 0); }, 0),
        valSB: sbl.reduce(function (a, x) { return a + (x.procVal || 0); }, 0)
      }
    };
  }

  // Aging per tahun (6 tahun terakhir s.d. tahun dashboard − 1): jumlah baris GI, qty, kategori
  function aging(series, year, histStart) {
    var out = [], years = [];
    for (var y = year - 6; y <= year - 1; y++) years.push(y);
    var lastBy = function (y) { var l = null; Object.keys(series || {}).forEach(function (d) { if (series[d] > 0 && +d.slice(0, 4) <= y) { if (!l || d > l) l = d; } }); return l; };
    years.forEach(function (y) {
      var n = 0, q = 0;
      Object.keys(series || {}).forEach(function (d) { if (+d.slice(0, 4) === y && series[d] > 0) { n++; q += series[d]; } });
      var cat;
      if (n > 0) cat = 'FAST MOVING';
      else {
        var l = lastBy(y - 1), gap = l ? y - +l.slice(0, 4) : null;
        if (gap != null && gap <= 1) cat = 'MODERATE';
        else if (gap != null && gap <= 4) cat = 'SLOW MOVING';
        else if (y - 5 < histStart) cat = 'TIDAK DAPAT DIKLASIFIKASIKAN';
        else cat = 'DEADSTOCK';
      }
      out.push({ y: y, n: n, q: q, cat: cat });
    });
    return out;
  }

  root.ROP = { compute: compute, aging: aging, DEFAULT_P: DEFAULT_P, edate: edate };

  // ======================= UI =======================
  root.RopModule = function (ctx) {
    var S = ctx.S, esc = ctx.esc;
    var nf0 = new Intl.NumberFormat('id-ID', { maximumFractionDigits: 0 });
    var nf1 = new Intl.NumberFormat('id-ID', { maximumFractionDigits: 1 });
    var nf2 = new Intl.NumberFormat('id-ID', { maximumFractionDigits: 2 });
    function q0(n) { return n == null || n === '' ? '—' : nf0.format(n); }
    function q1(n) { return n == null ? '—' : nf1.format(n); }
    function rp(n) { return n == null ? '—' : 'Rp ' + nf0.format(Math.round(n)); }
    function fd(s) { if (!s) return '—'; var p = s.split('-'); return +p[2] + ' ' + BLN[+p[1] - 1] + ' ' + p[0]; }
    var cache = { key: null, R: null };
    var ui = { tab: 'rutin', q: '', st: 'aktif', tier: '', limit: 200, sel: null };

    function dataKey() { return S.idx ? [S.idx, S.ds && S.ds.oa && S.ds.oa.date].join('|') + (S.idx.builtAt || '') : ''; }

    function build() {
      if (!S.idx || !S.ds) return null;
      if (cache.R && cache.idx === S.idx) return cache.R;
      var P = Object.assign({}, DEFAULT_P);
      var master = root.ROP_MASTER || { sb: {}, kimap: {} }, K = master.kimap || {};
      var nk = function (m) { return K[m] || m; };
      var gi = {}, stock = {}, info = {};
      var ds = S.ds;
      if (ds.mb51 && ds.mb51.agg) Object.keys(ds.mb51.agg).forEach(function (m0) {
        var a = ds.mb51.agg[m0], p = a.p && a.p[P.home];
        if (!p) return;
        var m = nk(m0), t = gi[m] || (gi[m] = {});
        Object.keys(p).forEach(function (d) { t[d] = (t[d] || 0) + p[d]; });
        if (!info[m]) info[m] = { d: a.d, u: a.u };
      });
      S.idx.mats.forEach(function (o, m0) {
        var m = nk(m0);
        var s = stock[m] || (stock[m] = {});
        [P.home, P.p2, P.p3].forEach(function (pl) { if (o.st && o.st[pl]) s[pl] = (s[pl] || 0) + o.st[pl]; });
        var inf = info[m] || (info[m] = {});
        if (m === m0 || !inf.d) { if (o.d) inf.d = o.d; if (o.u) inf.u = o.u; }
        if (o.st && o.st[P.home] > 0 && o.stv && o.stv[P.home]) inf.map = o.stv[P.home] / o.st[P.home];
      });
      var pos = ((ds.oa && ds.oa.pos) || []).filter(function (x) { return !x.plant || x.plant === P.home; }).map(function (x) { return Object.assign({}, x, { m: nk(x.m) }); });
      var oaMap = S.idx.oaMap;
      function contract(m) {
        var cands = [];
        [m].concat(Object.keys(K).filter(function (o) { return K[o] === m; })).forEach(function (code) {
          var o = S.idx.mats.get(code);
          if (o && o.oa) o.oa.forEach(function (l) { cands.push(l); });
        });
        if (!cands.length) return null;
        cands.sort(function (a, b) { return (b.active ? 1 : 0) - (a.active ? 1 : 0) || (b.ve || '').localeCompare(a.ve || '') || (a.pgRank || 99) - (b.pgRank || 99); });
        var l = cands[0], h = oaMap.get(l.po) || {};
        var dt = (h.z7 && h.z7.dt) || (h.zen && h.zen.dt) || null;
        return { oa: l.po, key: l.key, vendor: h.vendor || l.vendor || '', dt: dt, sisa: h.totalOpen != null && (h.tgtHdr > 0 || h.totalOpen > 0) ? h.totalOpen : null,
          ve: h.ve || l.ve || null, price: l.price || 0, title: h.title || '', active: l.active };
      }
      // reservasi open MB25 (plant W204) → stok tersedia = aktual − reservasi
      var resQ = {}, resList = {};
      ((ds.mb25 && ds.mb25.rows) || []).forEach(function (x) {
        if (x.plant && x.plant !== P.home) return;
        var m = nk(x.m);
        resQ[m] = (resQ[m] || 0) + (x.open || 0);
        (resList[m] = resList[m] || []).push(x);
      });
      var R = compute({ gi: gi, stock: stock, info: info, pos: pos, contract: contract, sb: master.sb || {}, res: resQ }, P);
      R.resList = resList;
      cache = { idx: S.idx, R: R };
      return R;
    }

    var STC = { 'KRITIS': 'bad', 'RE-ORDER': 'warn', 'MENUNGGU PO': 'info', 'AMAN': 'ok', 'STOK BERSAMA': 'sb', 'PERLU PENGADAAN': 'bad', 'BISA STO': 'warn', 'CUKUP': 'ok', 'TIDAK DIPAKAI': '' };
    function badge(s) { return s ? '<span class="rop-st ' + (STC[s] || '') + '">' + esc(s) + '</span>' : '<span class="small muted">non-FM</span>'; }
    function dateLine(R) {
      var sd = S.ds.stock && S.ds.stock.date, od = S.ds.oa && S.ds.oa.date, rd = S.ds.mb25 && S.ds.mb25.date;
      return 'Cut-off transaksi (MB51 terakhir): <b>' + fd(R.cut) + '</b> · Stok W204 per: <b>' + fd(sd) + '</b> · PO/ME3M per: <b>' + fd(od) + '</b> · Reservasi MB25 per: <b>' + (rd ? fd(rd) : 'belum ada (dianggap 0)') + '</b> · Tahun dashboard <b>' + R.year + '</b>';
    }
    function emptyMsg() {
      return '<div class="card empty"><h3>Data belum lengkap</h3><p>Re-Order Point membutuhkan data <b>ZMB52</b> (stok) dan <b>ZMB51 W204</b> (pemakaian). Upload di menu <a href="#/data">Data SAP</a>.</p></div>';
    }

    // ---------------- Notifikasi ----------------
    function renderNotif(view) {
      var R = build();
      if (!R) { view.innerHTML = emptyMsg(); return; }
      var s = R.sum;
      var tile = function (cls, lbl, n, tab, st) { return '<button class="rop-tile ' + cls + (ui.tab === tab && ui.st === st ? ' on' : '') + '" data-rop-tab="' + tab + '" data-rop-st="' + st + '"><span>' + lbl + '</span><b>' + nf0.format(n) + '</b></button>'; };
      var html = '<div class="card card-pad rop-head"><div class="small muted">' + dateLine(R) + '</div>' +
        (S.ds.oa && !(S.ds.oa.pos && S.ds.oa.pos.length) ? '<div class="small" style="color:var(--warn);margin-top:6px">⚠ Data PO outstanding belum ada — upload ulang file ME3M (kolom <i>Still to be delivered (qty)</i>) agar status MENUNGGU PO terhitung.</div>' : '') +
        '<div class="rop-tiles">' +
        tile('bad', 'Rutin – Kritis', s.kritis, 'rutin', 'KRITIS') + tile('warn', 'Rutin – Re-order', s.reorder, 'rutin', 'RE-ORDER') +
        tile('info', 'Rutin – Menunggu PO', s.menunggu, 'rutin', 'MENUNGGU PO') + tile('ok', 'Rutin – Aman', s.aman, 'rutin', 'AMAN') +
        tile('bad', 'Stok bersama – Perlu pengadaan', s.sbPerlu, 'sb', 'PERLU PENGADAAN') + tile('warn', 'Bisa STO (rutin + SB)', s.sto, 'sto', 'STO') +
        '</div><div class="small muted">Estimasi nilai order rutin (Kritis + Re-order): <b>' + rp(s.valOrder) + '</b> · Estimasi pengadaan stok bersama: <b>' + rp(s.valSB) + '</b></div></div>';
      html += '<div class="card card-pad"><div class="toolbar rop-tools">' +
        '<div class="rop-seg"><button class="' + (ui.tab === 'rutin' ? 'on' : '') + '" data-rop-tab="rutin" data-rop-st="aktif">Material rutin W204</button><button class="' + (ui.tab === 'sb' ? 'on' : '') + '" data-rop-tab="sb" data-rop-st="aktif">Stok bersama Zona 7</button><button class="' + (ui.tab === 'sto' ? 'on' : '') + '" data-rop-tab="sto" data-rop-st="STO">Bisa STO</button></div>' +
        '<input class="input sm" id="ropQ" placeholder="Cari kode / deskripsi…" value="' + esc(ui.q) + '" style="flex:1;min-width:180px">' +
        (ui.tab === 'rutin' ? '<select class="input sm" id="ropSt"><option value="aktif"' + (ui.st === 'aktif' ? ' selected' : '') + '>Kritis + Re-order + Menunggu PO</option>' +
          ['KRITIS', 'RE-ORDER', 'MENUNGGU PO', 'AMAN', 'semua'].map(function (v) { return '<option value="' + v + '"' + (ui.st === v ? ' selected' : '') + '>' + (v === 'semua' ? 'Semua material' : v) + '</option>'; }).join('') + '</select>' +
          '<select class="input sm" id="ropTier"><option value="">Semua tier</option><option value="TIER 1"' + (ui.tier === 'TIER 1' ? ' selected' : '') + '>Tier 1</option><option value="TIER 2"' + (ui.tier === 'TIER 2' ? ' selected' : '') + '>Tier 2</option></select>' : '') +
        (ui.tab === 'sb' ? '<select class="input sm" id="ropSt"><option value="aktif"' + (ui.st === 'aktif' ? ' selected' : '') + '>Perlu pengadaan + Bisa STO + Menunggu PO</option>' +
          ['PERLU PENGADAAN', 'BISA STO', 'MENUNGGU PO', 'CUKUP', 'TIDAK DIPAKAI', 'semua'].map(function (v) { return '<option value="' + v + '"' + (ui.st === v ? ' selected' : '') + '>' + (v === 'semua' ? 'Semua material' : v) + '</option>'; }).join('') + '</select>' : '') +
        '</div>';
      var q = ui.q.trim().toLowerCase();
      var match = function (r) { return !q || r.m.toLowerCase().indexOf(q) >= 0 || (r.d || '').toLowerCase().indexOf(q) >= 0; };
      var rows;
      if (ui.tab === 'sb') {
        rows = R.sb.filter(function (r) { return match(r) && (ui.st === 'semua' || (ui.st === 'aktif' ? /PERLU|BISA|MENUNGGU/.test(r.status) : r.status === ui.st)); });
        html += '<div class="small muted" style="margin:6px 0">' + rows.length + ' material · basis pemakaian W204 · DT default ' + R.P.dtSB + ' HK bila kosong</div>' +
          '<div class="table-wrap"><table class="grid rop-table"><thead><tr><th>Status W204</th><th>Kode</th><th>Deskripsi</th><th>Kel.</th><th class="num">Tersedia W204</th><th class="num">PO Outst.</th><th class="num">Tersedia W201</th><th class="num">Tersedia W202</th><th class="num">SS</th><th class="num">ROP</th><th class="num">Max</th><th class="num">Saran STO</th><th>Sumber</th><th class="num">Qty Pengadaan</th><th class="num">Est. Nilai</th><th>No OA</th><th>Supplier</th><th>Catatan</th></tr></thead><tbody>' +
          rows.slice(0, ui.limit).map(function (r) {
            return '<tr data-rop-m="' + esc(r.m) + '" class="click"><td>' + badge(r.status) + '</td><td class="mono">' + esc(r.m) + '</td><td>' + esc(r.d) + '</td><td>' + esc(r.group || '') + '</td><td class="num">' + q0(r.avail) + '</td><td class="num">' + q0(r.poOut) + '</td><td class="num">' + q0(r.w201) + '</td><td class="num">' + q0(r.w202) + '</td><td class="num">' + q1(r.ss) + '</td><td class="num">' + q0(r.rop) + '</td><td class="num">' + q0(r.max) + '</td><td class="num">' + (r.stoQty ? q0(r.stoQty) : '—') + '</td><td>' + esc(r.stoFrom || '') + '</td><td class="num">' + (r.procQty ? q0(r.procQty) : '—') + '</td><td class="num">' + (r.procVal ? nf0.format(Math.round(r.procVal)) : '—') + '</td><td class="mono">' + esc(r.oa || '—') + '</td><td>' + esc(r.vendor || '—') + '</td><td class="small">' + esc((r.notes || []).join('; ')) + '</td></tr>';
          }).join('') + '</tbody></table></div>';
      } else {
        rows = ui.tab === 'sto' ? R.rutin.filter(function (r) { return r.sto && match(r); }).concat(R.sb.filter(function (r) { return r.status === 'BISA STO' && match(r); }))
          : R.rutin.filter(function (r) {
            if (!match(r)) return false;
            if (ui.tier && r.tier !== ui.tier) return false;
            if (ui.st === 'semua') return true;
            if (ui.st === 'aktif') return /KRITIS|RE-ORDER|MENUNGGU/.test(r.status);
            return r.status === ui.st;
          });
        html += '<div class="small muted" style="margin:6px 0">' + rows.length + ' material · urutan: Kritis, Re-order, Menunggu PO, Aman · klik baris untuk Cek Material</div>' +
          '<div class="table-wrap"><table class="grid rop-table"><thead><tr><th>Status</th><th>Kode Material</th><th>Deskripsi</th><th>Sat</th><th>Tier FM</th><th class="num">Stok Aktual</th><th class="num">Reservasi Open</th><th class="num">Stok Tersedia</th><th class="num">PO Outst.</th><th class="num">Tersedia + PO</th><th class="num">Safety Stock</th><th class="num">ROP / Min</th><th class="num">Max</th><th>Basis</th><th class="num">Qty To Be Order</th><th class="num">Est. Nilai (Rp)</th><th>Opsi STO</th><th class="num">W201</th><th class="num">W202</th><th>No OA</th><th>Supplier</th><th class="num">DT (HK)</th><th class="num">Sisa Nilai Kontrak</th><th></th></tr></thead><tbody>' +
          rows.slice(0, ui.limit).map(function (r) {
            var inCart = ctx.inCart && ctx.inCart(r.m);
            var canOrder = (r.status === 'KRITIS' || r.status === 'RE-ORDER') && r.qtyOrder > 0;
            return '<tr data-rop-m="' + esc(r.m) + '" class="click"><td>' + badge(r.rStatus || r.status) + '</td><td class="mono">' + esc(r.m) + '</td><td>' + esc(r.d) + '</td><td>' + esc(r.u) + '</td><td>' + esc(r.tier || '—') + '</td><td class="num">' + q0(r.stock) + '</td><td class="num">' + (r.res ? q0(r.res) : '—') + '</td><td class="num">' + q0(r.avail) + '</td><td class="num">' + q0(r.poOut) + '</td><td class="num">' + q0(r.availPO) + '</td><td class="num">' + nf2.format(r.rSs) + '</td><td class="num"><b>' + q0(r.rRop) + '</b></td><td class="num">' + q0(r.rMax) + '</td><td class="small">' + r.basis + '</td><td class="num"><b>' + (r.qtyOrder ? q0(r.qtyOrder) : '—') + '</b></td><td class="num">' + (r.valOrder ? nf0.format(Math.round(r.valOrder)) : '—') + '</td><td>' + (r.sto ? '<span class="rop-st warn">BISA STO ' + esc(r.stoFromR) + '</span>' : '') + '</td><td class="num">' + (r.w201 ? q0(r.w201) : '—') + '</td><td class="num">' + (r.w202 ? q0(r.w202) : '—') + '</td><td class="mono">' + esc(r.oa || '—') + '</td><td class="small">' + esc(r.vendor || '—') + '</td><td class="num">' + r.rDt + '</td><td class="num">' + (r.sisa != null ? nf0.format(Math.round(r.sisa)) : '—') + '</td><td>' +
              (canOrder && ctx.addOrder ? '<button class="btn sm' + (inCart ? '' : ' primary') + '" data-rop-order="' + esc(r.m) + '" data-qty="' + r.qtyOrder + '" title="Masukkan ke Call Order (RO) dengan qty to be order">' + (inCart ? '✓ Call Order' : '+ Call Order') + '</button>' : '') + '</td></tr>';
          }).join('') + '</tbody></table></div>';
      }
      if (rows.length > ui.limit) html += '<div style="text-align:center;margin-top:10px"><button class="btn sm" data-rop-more="1">Tampilkan lebih banyak (' + (rows.length - ui.limit) + ' lagi)</button></div>';
      html += '</div>' + paramCard(R);
      view.innerHTML = html;
      bind(view, renderNotif);
    }

    function paramCard(R) {
      var P = R.P;
      return '<details class="card card-pad"><summary class="section-title" style="cursor:pointer">Cara hitung &amp; parameter</summary><ol class="steps small">' +
        '<li>Pemakaian W204 dari <b>ZMB51</b> (padanan KIMAP lama → baru digabung). Rata-rata bulanan dihitung dari 2 basis 24 bulan: <b>STATIS</b> (Jan ' + (R.year - 2) + ' – Des ' + (R.year - 1) + ') dan <b>BERJALAN</b> (24 bulan s.d. cut-off ' + fd(R.cut) + '); dipakai basis dengan rata-rata tertinggi.</li>' +
        '<li>Lead time = delivery time kontrak (List Kontrak Zona 7 / ZEN Tools, default ' + P.dtDef + ' HK) + order point ' + P.op + ' HK. ' + P.hk + ' HK = 1 bulan.</li>' +
        '<li>Safety Stock = ' + P.sf + ' × std dev bulanan × √(lead time ÷ ' + P.hk + ') · ROP/Min = ⌈SS + pemakaian selama lead time⌉ · Max = ⌈ROP + ' + P.maxM + ' bulan pemakaian⌉.</li>' +
        '<li>Hanya material <b>fast moving</b> (keluar di ' + (R.year - 2) + ' dan/atau ' + (R.year - 1) + ' → Tier 1 / Tier 2) yang masuk notifikasi. <b>Stok tersedia = stok aktual W204 (ZMB52) − reservasi open (MB25)</b>; PO outstanding dari ME3M (<i>Still to be delivered</i>).</li>' +
        '<li>Status: AMAN bila stok tersedia ≥ ROP · MENUNGGU PO bila tersedia + PO ≥ ROP · KRITIS bila tersedia &lt; SS · selain itu RE-ORDER. Qty to be order = Max − (tersedia + PO), dibatasi sisa nilai kontrak ÷ harga.</li>' +
        '<li>Stok bersama Zona 7 (' + Object.keys((root.ROP_MASTER || {}).sb || {}).length + ' material OCTG &amp; chemical): bila di bawah ROP → BISA STO dari ' + P.p2 + '/' + P.p3 + ' bila ada stok, selain itu PERLU PENGADAAN.</li></ol></details>';
    }

    // ---------------- Cek Material ----------------
    function renderCek(view, m) {
      var R = build();
      if (!R) { view.innerHTML = emptyMsg(); return; }
      if (m) ui.sel = m;
      if (!ui.sel) ui.sel = (R.rutin[0] && R.rutin[0].m) || null;
      var r = ui.sel ? R.byM[ui.sel] : null;
      var opts = R.rutin.concat(R.sb).map(function (x) { return '<option value="' + esc(x.m) + '">' + esc(x.d) + '</option>'; }).join('');
      var html = '<div class="card card-pad rop-pick"><label class="small muted">KODE MATERIAL</label><div class="toolbar"><input class="input" id="ropPick" list="ropList" placeholder="Ketik kode KIMAP atau deskripsi…" value="' + esc(ui.sel || '') + '" style="flex:1;min-width:220px;font-family:var(--mono, monospace)"><datalist id="ropList">' + opts + '</datalist><button class="btn primary" id="ropGo">Tampilkan</button></div>' +
        '<div class="small muted" style="margin-top:6px">' + dateLine(R) + '</div></div>';
      if (!r) { view.innerHTML = html + '<div class="card empty"><h3>Material tidak ditemukan</h3><p>Material belum pernah keluar / di-PO di W204 sejak ' + R.P.histStart + ' dan tidak ada stoknya.</p></div>'; bindCek(view); return; }
      var isSB = !!r.sb;
      var stName = isSB ? r.status : r.rStatus;
      html += '<div class="card card-pad"><div class="rop-title"><div><div class="mono small muted">' + esc(r.m) + '</div><h2 style="margin:2px 0">' + esc(r.d) + '</h2><div class="small muted">Satuan: ' + esc(r.u) + ' · Lead time ' + (isSB ? r.lt : r.rLt) + ' HK · Basis ' + r.basis + '</div></div><div class="rop-badges">' +
        (isSB ? '<span class="rop-st sb">STOK BERSAMA ' + esc(r.group || '') + '</span>' : '') + badge(stName) + (r.tier ? '<span class="rop-st info">' + r.tier + '</span>' : '<span class="rop-st">NON-FM</span>') + '</div></div>' +
        '<div class="rop-decision ' + (STC[stName] || '') + '">' + decision(r, R) + '</div>' +
        '<div class="rop-kpis">' +
        kpi('Stok tersedia', q0(r.avail), 'aktual ' + q0(r.stock) + ' − reservasi ' + q0(r.res)) +
        kpi('Tersedia + PO', q0(r.availPO), 'PO outstanding ' + q0(r.poOut)) +
        kpi('Safety stock', q1(isSB ? r.ss : r.rSs), 'SF ' + R.P.sf + ' × SDL') +
        kpi('ROP / Min', q0(isSB ? r.rop : r.rRop), 'SS + lead time stock ' + q1(isSB ? r.ltStock : r.rLtStock)) +
        kpi('Max', q0(isSB ? r.max : r.rMax), 'ROP + ' + R.P.maxM + ' bln pemakaian') +
        (isSB ? kpi('Saran STO', r.stoQty ? q0(r.stoQty) : '—', r.stoFrom ? 'dari ' + r.stoFrom : 'W201 ' + q0(r.w201) + ' · W202 ' + q0(r.w202)) + kpi('Qty pengadaan', r.procQty ? q0(r.procQty) : '—', '± ' + rp(r.procVal))
          : kpi('Qty to be order', r.qtyOrder ? q0(r.qtyOrder) : '—', 'Max − (tersedia + PO)') + kpi('Est. nilai order', r.valOrder ? fmtShort(r.valOrder) : '—', rp(r.valOrder) + ' · harga ' + rp(r.price))) +
        kpi('Pemakaian / bulan', q1(isSB ? r.avg : r.rAvg), 'basis ' + r.basis) +
        '</div>' +
        (!isSB && r.sto ? '<div class="rop-note warn">⇄ BISA STO – tersedia W201: ' + q0(r.w201) + ' · W202: ' + q0(r.w202) + ' ' + esc(r.u) + '. Pertimbangkan STO dari ' + esc(r.stoFromR) + ' sebelum PR/PO.</div>' : '') +
        (r.notes && r.notes.length ? '<div class="rop-note">Catatan: ' + esc(r.notes.join(' · ')) + '</div>' : '') +
        ((stName === 'KRITIS' || stName === 'RE-ORDER') && r.qtyOrder > 0 && ctx.addOrder ? '<div style="margin-top:10px"><button class="btn primary" data-rop-order="' + esc(r.m) + '" data-qty="' + r.qtyOrder + '">+ Masukkan ke Call Order (' + q0(r.qtyOrder) + ' ' + esc(r.u) + ')</button> <button class="btn" data-act="analisa" data-m="' + esc(r.m) + '">Analisa Material (MB51)</button></div>' : '<div style="margin-top:10px"><button class="btn sm" data-act="analisa" data-m="' + esc(r.m) + '">Analisa Material (MB51)</button></div>') +
        '</div>';
      // panel info
      var ct = r.contract;
      html += '<div class="rop-panels">' +
        panel('Kontrak &amp; PO', [
          ['Supplier', esc(r.vendor || '—')], ['No OA', r.oa ? '<a href="#/kontrak/' + esc(r.oa) + '" class="mono">' + esc(r.oa) + '</a>' : '—'],
          ['Judul kontrak', esc((ct && ct.title) || '—')], ['Delivery / lead time', (isSB ? r.dt : r.rDt) + ' / ' + (isSB ? r.lt : r.rLt) + ' HK' + (ct && ct.dt ? '' : ' (default)')],
          ['Sisa nilai kontrak', r.sisa != null ? rp(r.sisa) : '—'], ['Sisa waktu kontrak', r.sisaHari != null ? nf0.format(r.sisaHari) + ' hari' + (ct && ct.ve ? ' (s/d ' + fd(ct.ve) + ')' : '') : '—'],
          ['Harga satuan', rp(r.price)], ['PO outstanding (akan datang)', q0(r.poOut) + (r.nPoOpen ? ' · ' + r.nPoOpen + ' item PO open' : '')], ['Status PO', r.nPoOpen ? 'ADA PO OUTSTANDING' : 'TIDAK ADA PO']
        ]) +
        panel('Pemakaian &amp; aging', [
          ['Tier fast moving (' + (R.year - 2) + '–' + (R.year - 1) + ')', r.tier || '–'], ['Keluar ' + (R.year - 2) + ' / ' + (R.year - 1), q0(r.qA) + ' / ' + q0(r.qB) + ' ' + esc(r.u)],
          ['Rata2/bln basis statis', q1(r.avgS)], ['Rata2/bln basis berjalan', q1(r.avgR)], ['Basis dipakai (tertinggi)', r.basis],
          ['Std dev bulanan', q1(isSB ? r.sd : r.rSd)], ['Keluar terakhir', r.last ? fd(r.last) + ' · ' + nf0.format(r.daysSince) + ' hari' : '—'],
          ['Bulan ada keluar (24 bln)', q0(r.nMonths)], ['Stok zona W204 + W201 + W202', q0(r.stock + r.w201 + r.w202)]
        ]) + '</div>';
      // grafik
      var ag = root.ROP.aging(seriesOf(r.m), R.year, R.P.histStart);
      html += '<div class="rop-charts">' +
        chartCard('Stok vs SS / ROP / Max', chartStock(r, isSB)) +
        chartCard('Jumlah issue per tahun (aging)', chartYears(ag)) +
        chartCard('Pemakaian 24 bulan s.d. cut-off', chartMonths(r, R)) + '</div>';
      // tabel aging + GI terakhir + riwayat PO
      var gis = Object.keys(seriesOf(r.m)).filter(function (d) { return seriesOf(r.m)[d] > 0; }).sort().reverse().slice(0, 5);
      html += '<div class="rop-panels">' +
        '<div class="card card-pad rop-aging"><h4 class="section-title">Pergerakan per tahun (aging)</h4><div class="table-wrap"><table class="grid"><thead><tr><th>Tahun</th>' + ag.map(function (a) { return '<th class="num">' + a.y + '</th>'; }).join('') + '</tr></thead><tbody>' +
        '<tr><td>Jumlah issue (baris GI)</td>' + ag.map(function (a) { return '<td class="num">' + (a.n || '—') + '</td>'; }).join('') + '</tr>' +
        '<tr><td>Qty issued</td>' + ag.map(function (a) { return '<td class="num">' + (a.q ? q0(a.q) : '—') + '</td>'; }).join('') + '</tr>' +
        '<tr><td>Kategori</td>' + ag.map(function (a) { return '<td class="small"><span class="rop-age ' + a.cat.split(' ')[0].toLowerCase() + '">' + a.cat + '</span></td>'; }).join('') + '</tr></tbody></table></div></div>' +
        '<div class="card card-pad"><h4 class="section-title">5 tanggal pengeluaran terakhir</h4>' + (gis.length ? '<table class="grid"><thead><tr><th>#</th><th>Tanggal posting</th><th class="num">Qty</th></tr></thead><tbody>' + gis.map(function (d, i) { return '<tr><td>' + (i + 1) + '</td><td>' + fd(d) + '</td><td class="num">' + q0(seriesOf(r.m)[d]) + '</td></tr>'; }).join('') + '</tbody></table>' : '<div class="muted small">Belum ada pengeluaran di W204.</div>') + '</div></div>';
      var rl = (R.resList && R.resList[r.m]) || [];
      html += '<div class="card card-pad"><h4 class="section-title">Reservasi open W204 (MB25)</h4>' + (rl.length ? '<div class="table-wrap"><table class="grid"><thead><tr><th>No Reservasi / Item</th><th>Tgl Kebutuhan</th><th class="num">Qty Reservasi</th><th class="num">Sudah Diambil</th><th class="num">Qty Open</th><th>Pemohon / Penerima</th><th>Cost Center / Order</th></tr></thead><tbody>' +
        rl.slice().sort(function (a, b) { return (a.date || '').localeCompare(b.date || ''); }).map(function (x) { return '<tr><td class="mono">' + esc(x.res) + (x.item ? ' / ' + esc(x.item) : '') + '</td><td>' + fd(x.date) + '</td><td class="num">' + q0(x.req) + '</td><td class="num">' + q0(x.wd) + '</td><td class="num"><b>' + q0(x.open) + '</b></td><td class="small">' + esc(x.rcp || '—') + '</td><td class="small">' + esc([x.cc, x.order].filter(Boolean).join(' · ') || '—') + '</td></tr>'; }).join('') +
        '</tbody></table></div>' : '<div class="muted small">' + (S.ds.mb25 ? 'Tidak ada reservasi open untuk material ini.' : 'Data MB25 belum diupload — reservasi dianggap 0.') + '</div>') + '</div>';
      html += '<div class="card card-pad"><h4 class="section-title">Riwayat PO W204 (terbaru di atas)</h4>' + (r.pos.length ? '<div class="table-wrap"><table class="grid"><thead><tr><th>No PO / Item</th><th>Tgl PO</th><th>Supplier</th><th>No OA</th><th class="num">Qty PO</th><th class="num">Still to deliver</th><th>Status</th><th class="num">Harga (Rp)</th></tr></thead><tbody>' +
        r.pos.slice(0, 15).map(function (p) { return '<tr><td class="mono">' + esc(p.po) + ' / ' + esc(p.item) + '</td><td>' + fd(p.date) + '</td><td class="small">' + esc(p.vendor || '') + '</td><td class="mono">' + esc(p.oa || '—') + '</td><td class="num">' + q0(p.qty) + '</td><td class="num">' + q0(p.open) + '</td><td>' + (p.open > 0 ? '<span class="rop-st info">OUTSTANDING</span>' : '<span class="small muted">SELESAI</span>') + '</td><td class="num">' + nf0.format(p.price || 0) + '</td></tr>'; }).join('') +
        '</tbody></table></div>' + (r.pos.length > 15 ? '<div class="small muted">Menampilkan 15 dari ' + r.pos.length + ' item PO.</div>' : '') : '<div class="muted small">' + (S.ds.oa && S.ds.oa.pos && S.ds.oa.pos.length ? 'Tidak ada PO W204 untuk material ini.' : 'Data PO belum ada — upload ulang file ME3M.') + '</div>') + '</div>';
      view.innerHTML = html;
      bindCek(view);
    }
    function seriesOf(m) {
      var K = (root.ROP_MASTER || {}).kimap || {}, out = {};
      [m].concat(Object.keys(K).filter(function (o) { return K[o] === m; })).forEach(function (code) {
        var a = S.ds.mb51 && S.ds.mb51.agg[code], p = a && a.p && a.p[DEFAULT_P.home];
        if (p) Object.keys(p).forEach(function (d) { out[d] = (out[d] || 0) + p[d]; });
      });
      return out;
    }
    function decision(r, R) {
      var u = esc(r.u);
      if (r.sb) {
        if (r.status === 'BISA STO') return '⇄ BISA STO – stok W204 ' + q0(r.avail) + ' ' + u + ' di bawah ROP ' + q0(r.rop) + '. Ajukan STO ' + q0(r.stoQty) + ' ' + u + ' dari ' + esc(r.stoFrom) + (r.procQty ? '; sisa ' + q0(r.procQty) + ' via pengadaan' : '') + '.';
        if (r.status === 'PERLU PENGADAAN') return '⚠ PERLU PENGADAAN – stok W204 ' + q0(r.avail) + ' ' + u + ' di bawah ROP ' + q0(r.rop) + ' dan W201/W202 tidak ada stok. Pengadaan ' + q0(r.procQty) + ' ' + u + ' (± ' + rp(r.procVal) + ')' + (r.oa ? ' · OA ' + esc(r.oa) + ' – ' + esc(r.vendor) : '') + '.';
        if (r.status === 'MENUNGGU PO') return '⏳ MENUNGGU PO – stok W204 di bawah ROP, tertutup PO outstanding ' + q0(r.poOut) + ' ' + u + '. Pantau kedatangan.';
        if (r.status === 'CUKUP') return '✓ CUKUP – stok W204 ' + q0(r.avail) + ' ' + u + ' ≥ ROP ' + q0(r.rop) + '.';
        return 'Material stok bersama ini tidak dipakai W204 dalam 24 bulan terakhir.';
      }
      var s = r.rStatus;
      if (s === 'KRITIS') return '⚠ KRITIS – stok tersedia ' + q0(r.avail) + ' ' + u + ' di bawah safety stock ' + q1(r.rSs) + '. Kebutuhan order ' + q0(r.qtySaran) + ' ' + u +
        (r.qtyKontrak != null && r.qtyKontrak < r.qtySaran ? (r.qtyKontrak > 0 ? ' – sisa nilai kontrak hanya cukup ' + q0(r.qtyKontrak) + ' (± ' + rp(r.valOrder) + '), perlu kontrak/PR tambahan' : ' – sisa nilai kontrak tidak cukup, perlu kontrak/PR baru') : ' (± ' + rp(r.valOrder) + ')') +
        (r.oa ? ' · OA ' + esc(r.oa) + ' – ' + esc(r.vendor) : '') + '.';
      if (s === 'RE-ORDER') return '↻ RE-ORDER – stok tersedia ' + q0(r.avail) + ' ' + u + ' di bawah ROP ' + q0(r.rRop) + '. Order ' + q0(r.qtyOrder) + ' ' + u + ' (± ' + rp(r.valOrder) + ')' + (r.oa ? ' · OA ' + esc(r.oa) + ' – ' + esc(r.vendor) : '') + '.';
      if (s === 'MENUNGGU PO') return '⏳ MENUNGGU PO – stok tersedia ' + q0(r.avail) + ' ' + u + ' di bawah ROP ' + q0(r.rRop) + ', tertutup PO outstanding ' + q0(r.poOut) + ' ' + u + '. Pantau kedatangan.';
      if (s === 'AMAN') return '✓ AMAN – stok tersedia ' + q0(r.avail) + ' ' + u + ' ≥ ROP ' + q0(r.rRop) + '.';
      return 'BUKAN FAST MOVING – tidak keluar di ' + (R.year - 2) + ' maupun ' + (R.year - 1) + ', tidak masuk notifikasi ROP.';
    }
    function fmtShort(n) { return n >= 1e9 ? 'Rp ' + nf2.format(n / 1e9) + ' M' : n >= 1e6 ? 'Rp ' + nf1.format(n / 1e6) + ' jt' : rp(n); }
    function kpi(l, v, s) { return '<div class="rop-kpi"><div class="l">' + l + '</div><div class="v">' + v + '</div><div class="s">' + s + '</div></div>'; }
    function panel(t, rows) { return '<div class="card card-pad"><h4 class="section-title">' + t + '</h4><table class="rop-kv">' + rows.map(function (x) { return '<tr><td>' + x[0] + '</td><td>' + x[1] + '</td></tr>'; }).join('') + '</table></div>'; }
    function chartCard(t, svg) { return '<div class="card card-pad"><h4 class="section-title">' + t + '</h4>' + svg + '</div>'; }

    // ---- grafik SVG sederhana ----
    function chartStock(r, isSB) {
      var ss = isSB ? r.ss : r.rSs, rop = isSB ? r.rop : r.rRop, mx = isSB ? r.max : r.rMax;
      var bars = [['Stok aktual', r.stock], ['Stok tersedia', r.avail], ['Tersedia + PO', r.availPO]];
      var top = Math.max(1, mx, ss, rop, r.stock, r.availPO) * 1.15, W = 320, H = 180, pl = 34, pb = 26, ch = H - pb - 8;
      var y = function (v) { return 8 + ch - v / top * ch; };
      var s = '<svg viewBox="0 0 ' + W + ' ' + H + '" class="rop-svg">';
      [0, .5, 1].forEach(function (f) { var v = top * f; s += '<line x1="' + pl + '" x2="' + W + '" y1="' + y(v) + '" y2="' + y(v) + '" class="gl"/><text x="' + (pl - 4) + '" y="' + (y(v) + 3) + '" class="ax" text-anchor="end">' + nf0.format(v) + '</text>'; });
      var bw = (W - pl) / 3;
      bars.forEach(function (b, i) { var x = pl + i * bw + bw * 0.25, h = Math.max(0, b[1]) / top * ch; s += '<rect x="' + x + '" y="' + (8 + ch - h) + '" width="' + bw * 0.5 + '" height="' + h + '" class="bar"/><text x="' + (x + bw * .25) + '" y="' + (8 + ch - h - 3) + '" class="val" text-anchor="middle">' + nf0.format(b[1]) + '</text><text x="' + (x + bw * .25) + '" y="' + (H - 8) + '" class="ax" text-anchor="middle">' + b[0] + '</text>'; });
      [[ss, 'ss', 'SS'], [rop, 'rop', 'ROP'], [mx, 'mx', 'Max']].forEach(function (L) { s += '<line x1="' + pl + '" x2="' + W + '" y1="' + y(L[0]) + '" y2="' + y(L[0]) + '" class="ln ' + L[1] + '"/><text x="' + (W - 2) + '" y="' + (y(L[0]) - 3) + '" class="ax ' + L[1] + '" text-anchor="end">' + L[2] + ' ' + nf1.format(L[0]) + '</text>'; });
      return s + '</svg>';
    }
    function chartYears(ag) {
      var W = 320, H = 180, pl = 26, pb = 22, ch = H - pb - 14, top = Math.max(1, Math.max.apply(null, ag.map(function (a) { return a.n; }))) * 1.15;
      var s = '<svg viewBox="0 0 ' + W + ' ' + H + '" class="rop-svg">', bw = (W - pl) / ag.length;
      ag.forEach(function (a, i) { var h = a.n / top * ch, x = pl + i * bw + bw * .2; s += '<rect x="' + x + '" y="' + (14 + ch - h) + '" width="' + bw * .6 + '" height="' + h + '" class="bar"/>' + (a.n ? '<text x="' + (x + bw * .3) + '" y="' + (14 + ch - h - 3) + '" class="val" text-anchor="middle">' + a.n + '</text>' : '') + '<text x="' + (x + bw * .3) + '" y="' + (H - 6) + '" class="ax" text-anchor="middle">' + a.y + '</text>'; });
      return s + '</svg>';
    }
    function chartMonths(r, R) {
      var vals = r.basis === 'BERJALAN' || true ? r.bR : r.bS, avg = r.sb ? r.avg : r.rAvg;
      var W = 320, H = 180, pl = 26, pb = 30, ch = H - pb - 10, top = Math.max(1, avg, Math.max.apply(null, vals)) * 1.15;
      var s = '<svg viewBox="0 0 ' + W + ' ' + H + '" class="rop-svg">', bw = (W - pl) / 24;
      vals.forEach(function (v, i) {
        var h = v / top * ch, x = pl + i * bw + bw * .15, end = R.roll[i][1];
        s += '<rect x="' + x + '" y="' + (10 + ch - h) + '" width="' + bw * .7 + '" height="' + h + '" class="bar"><title>' + fd(R.roll[i][0]) + ' – ' + fd(end) + ': ' + nf0.format(v) + '</title></rect>';
        if (i % 3 === 0) s += '<text x="' + (x + bw * .35) + '" y="' + (H - 14) + '" class="ax" text-anchor="middle">' + BLN[+end.slice(5, 7) - 1] + '-' + end.slice(2, 4) + '</text>';
      });
      var ya = 10 + ch - avg / top * ch;
      s += '<line x1="' + pl + '" x2="' + W + '" y1="' + ya + '" y2="' + ya + '" class="ln rop"/><text x="' + (W - 2) + '" y="' + (ya - 3) + '" class="ax rop" text-anchor="end">rata-rata ' + nf1.format(avg) + '/bln</text>';
      [0, 1].forEach(function (f) { var v = top / 1.15 * f; s += '<text x="' + (pl - 4) + '" y="' + (10 + ch - v / top * ch + 3) + '" class="ax" text-anchor="end">' + nf0.format(v) + '</text>'; });
      return s + '<text x="' + pl + '" y="' + (H - 2) + '" class="ax">Batang = qty keluar per bulan (basis berjalan)</text></svg>';
    }

    // ---------------- event ----------------
    function bind(view, again) {
      view.querySelectorAll('[data-rop-tab]').forEach(function (b) { b.addEventListener('click', function () { ui.tab = b.getAttribute('data-rop-tab'); ui.st = b.getAttribute('data-rop-st') || 'aktif'; ui.limit = 200; again(view); }); });
      var q = view.querySelector('#ropQ');
      if (q) q.addEventListener('input', debounce(function () { ui.q = q.value; ui.limit = 200; again(view); var n = view.querySelector('#ropQ'); if (n) { n.focus(); n.setSelectionRange(n.value.length, n.value.length); } }, 250));
      var st = view.querySelector('#ropSt'); if (st) st.addEventListener('change', function () { ui.st = st.value; ui.limit = 200; again(view); });
      var ti = view.querySelector('#ropTier'); if (ti) ti.addEventListener('change', function () { ui.tier = ti.value; again(view); });
      var mo = view.querySelector('[data-rop-more]'); if (mo) mo.addEventListener('click', function () { ui.limit += 300; again(view); });
      view.querySelectorAll('[data-rop-order]').forEach(function (b) { b.addEventListener('click', function (e) { e.stopPropagation(); ctx.addOrder(b.getAttribute('data-rop-order'), +b.getAttribute('data-qty')); again(view); }); });
      view.querySelectorAll('tr[data-rop-m]').forEach(function (tr) { tr.addEventListener('click', function () { location.hash = '#/rop-cek/' + encodeURIComponent(tr.getAttribute('data-rop-m')); }); });
    }
    function bindCek(view) {
      var inp = view.querySelector('#ropPick'), go = view.querySelector('#ropGo');
      var open = function () { var v = (inp.value || '').trim(); if (!v) return; var R = build(); if (!R.byM[v]) { var lv = v.toLowerCase(); var hit = R.rutin.concat(R.sb).filter(function (x) { return x.m.toLowerCase() === lv || (x.d || '').toLowerCase().indexOf(lv) >= 0; })[0]; if (hit) v = hit.m; } location.hash = '#/rop-cek/' + encodeURIComponent(v); };
      if (go) go.addEventListener('click', open);
      if (inp) { inp.addEventListener('keydown', function (e) { if (e.key === 'Enter') open(); }); inp.addEventListener('change', function () { if (build().byM[inp.value.trim()]) open(); }); }
      view.querySelectorAll('[data-rop-order]').forEach(function (b) { b.addEventListener('click', function () { ctx.addOrder(b.getAttribute('data-rop-order'), +b.getAttribute('data-qty')); }); });
    }
    function debounce(fn, ms) { var t; return function () { clearTimeout(t); t = setTimeout(fn, ms); }; }

    return { renderNotif: renderNotif, renderCek: renderCek, build: build, summary: function () { var R = build(); return R ? R.sum : null; }, reset: function () { cache = { key: null, R: null }; } };
  };
})(this);
