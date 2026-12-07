// Jalankan: node --test
// Memastikan perhitungan sama dengan sheet "Dashboard Kontrak" pada Excel rekap (data s/d Oktober 2026).
const test = require('node:test');
const assert = require('node:assert');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');
const H = require('../js/hitung.js');

function muat(file) {
  const ctx = {window: {}};
  vm.runInNewContext(fs.readFileSync(path.join(__dirname, '..', 'data', file), 'utf8'), ctx);
  return ctx.window;
}
const master = muat('master-default.js').DEFAULT_MASTER;
const pakai = muat('pemakaian-awal.js').DEFAULT_PEMAKAIAN;

test('ringkasan sama dengan Excel', () => {
  const h = H.hitungSemua(pakai.rows, master, {});
  const r = h.ringkasan;
  assert.strictEqual(r.periode, '2026-10');
  assert.strictEqual(r.total, 10582300000);
  assert.strictEqual(r.nilai, 15959250000);
  assert.strictEqual(r.sisa, 5376950000);
  assert.strictEqual(r.bulan_kontrak, 60);
  assert.strictEqual(r.bulan_berjalan, 27);
  assert.strictEqual(r.ideal_bulanan, 265987500);
  assert.strictEqual(Math.round(r.realisasi_bulanan), 391937037);
  assert.strictEqual(r.status, '▲ Di atas ideal');
  assert.strictEqual(r.rata12, 327772500);
  assert.strictEqual(r.proyeksi, 21398792500);
  assert.strictEqual(h.tanpaTarif.length, 0);
});

test('tagihan per bulan sama dengan Excel', () => {
  const b = H.hitungSemua(pakai.rows, master, {}).bulanan;
  assert.strictEqual(b.length, 60);
  assert.strictEqual(b[0].tagihan, 301260000);   // Agustus 2024
  assert.strictEqual(b[2].tagihan, 978410000);   // Oktober 2024
  assert.strictEqual(b[26].tagihan, 328180000);  // Oktober 2026
  assert.strictEqual(b[26].kumulatif, 10582300000);
});

test('cut-off manual', () => {
  const r = H.hitungSemua(pakai.rows, master, {cutoff: '2025-12'}).ringkasan;
  assert.strictEqual(r.bulan_berjalan, 17);
  assert.strictEqual(r.total, 7376190000);
});

test('ganti kontrak: pemakaian dibagi menurut masa kontrak', () => {
  const m = JSON.parse(JSON.stringify(master));
  m.kontrak[0].akhir = '2025-12-31';
  m.kontrak.push({no_kontrak: 'BARU-1', vendor: 'Vendor Baru', nilai: 5e9, mulai: '2026-01-01', akhir: '2027-12-31'});
  m.tarif.push(...master.tarif.map((t) => ({...t, no_kontrak: 'BARU-1'})));
  const baru = H.hitungSemua(pakai.rows, m, {}).ringkasan;          // otomatis = kontrak terbaru
  const lama = H.hitungSemua(pakai.rows, m, {kontrak: master.kontrak[0].no_kontrak}).ringkasan;
  assert.strictEqual(baru.no_kontrak, 'BARU-1');
  assert.strictEqual(baru.total + lama.total, 10582300000);
  assert.strictEqual(lama.total, 7376190000);
});
