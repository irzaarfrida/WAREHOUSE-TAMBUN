// Jalankan: XLSX=path/ke/Rekap.xlsx node --test
// Tes ini dilewati bila variabel XLSX tidak diisi.
const test = require('node:test');
const assert = require('node:assert');
const fs = require('node:fs');
const X = require('../js/xlsx-reader.js');

test('membaca sheet Input Timesheet & Input Surat Jalan', {skip: !process.env.XLSX && 'isi XLSX=path file rekap'}, async () => {
  const buf = fs.readFileSync(process.env.XLSX);
  const r = await X.baca({name: 'rekap.xlsx', arrayBuffer: async () => buf.buffer.slice(buf.byteOffset, buf.byteOffset + buf.length)});
  assert.ok(r.rows.length > 0);
  assert.strictEqual(r.rows.length, r.ts + r.sj);
  for (const row of r.rows) assert.match(row[0], /^\d{4}-\d{2}-\d{2}$/);
});
