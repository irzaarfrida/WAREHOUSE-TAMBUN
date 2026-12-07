# Dashboard Monitoring Kontrak Angber

Dashboard pemakaian kontrak **sewa alat & angkutan berat** (crane dan trailer/angkutan) untuk memantau keterserapan nilai kontrak: total tagihan dibanding nilai kontrak, realisasi rata-rata per bulan dibanding ideal, status pemakaian, dan proyeksi sampai akhir kontrak.

Dashboard ini berupa halaman web statis, tanpa server dan tanpa database. Data dibaca dan dihitung langsung di browser.

## Fitur

**Menu Dashboard**
- Kartu ringkasan: nilai kontrak, total tagihan s/d periode, % terserap, sisa nilai, rata-rata ideal/bulan, realisasi rata-rata/bulan, % terhadap ideal, status (▲ di atas / ✔ sejalan / ▼ di bawah ideal).
- Catatan pemakaian: progres nilai terserap vs waktu berjalan, selisih kumulatif terhadap rencana ideal, proyeksi tagihan sampai akhir kontrak, kebutuhan per bulan agar kontrak terserap penuh, dan peringatan bila diperkirakan melebihi nilai kontrak.
- Grafik: donat tagihan vs sisa kontrak, tagihan per bulan (24 bulan terakhir) vs ideal, kumulatif vs ideal + proyeksi.
- Rincian tagihan per jenis armada dan per fungsi.
- Tabel keterserapan per bulan untuk seluruh masa kontrak.
- Pilihan kontrak dan pilihan "data s/d periode" (cut-off).

**Menu Upload data Excel**
- Unggah file rekap `.xlsx`. Halaman menampilkan pratinjau (jumlah baris, jam, trip, periode) dan peringatan bila ada tarif yang belum ada di master atau tanggal di luar masa kontrak.
- Klik **Simpan** untuk mengganti seluruh data pemakaian dengan isi file.
- File hanya dibaca di browser dan tidak dikirim ke mana pun.

**Menu Master kontrak & tarif**
- Ubah data kontrak: nomor, vendor, nilai, tanggal mulai/berakhir.
- **Ganti kontrak**: isi data kontrak baru, lalu klik *Simpan sebagai kontrak baru (salin tarif)*. Setiap baris pemakaian dihitung ke kontrak yang masa berlakunya mencakup tanggal pemakaian tersebut.
- Tambah, ubah, atau hapus tarif per jenis alat/armada dan range jarak.
- Unduh/impor cadangan master (JSON), dan unduh `master-default.js` untuk dibagikan lewat repo.

## Format file Excel

File `.xlsx` mengikuti template rekap yang sudah dipakai. Urutan kolom bebas, tetapi nama sheet dan judul kolom harus sama:

| Sheet | Kolom yang dibaca |
|---|---|
| `Input Timesheet` | Tanggal, Fungsi, Jenis Alat, Jam Ditagih |
| `Input Surat Jalan` | Tanggal, Fungsi, Jenis Armada, Range Jarak (Km), Jumlah Trip |

- Baris judul kolom dicari otomatis di 15 baris pertama (baris yang memuat "Tanggal").
- Baris dengan kolom Tanggal kosong dilewati.
- Mobilisasi/Demobilisasi dicatat di *Input Surat Jalan* dengan Range Jarak `Mobilisasi` atau `Demobilisasi`.
- Nama jenis alat/armada dan range jarak harus sama persis dengan yang ada di master tarif.

## Cara menghitung

| Ukuran | Rumus |
|---|---|
| Tagihan | jam ditagih (timesheet) atau jumlah trip/unit (surat jalan) × tarif kontrak sesuai jenis & range |
| Jumlah bulan kontrak | `ROUND((akhir − mulai + 1) / (365,25/12))` |
| Ideal / bulan | nilai kontrak ÷ jumlah bulan kontrak |
| Realisasi rata-rata / bulan | total tagihan ÷ bulan berjalan |
| Status | ≥ 110% ideal = di atas; 90–110% = sejalan; < 90% = di bawah |
| Proyeksi | total tagihan + rata-rata 12 bulan terakhir × sisa bulan kontrak |

Rumus ini sama dengan sheet *Dashboard Kontrak* di file Excel rekap, dan tes otomatis memastikan hasilnya cocok (lihat bagian Pengujian).

## Menjalankan

**Di komputer sendiri:** unduh/clone repo, lalu buka `index.html` di Chrome, Edge, atau Firefox (klik dua kali). Tidak perlu instalasi atau internet, karena library grafik (d3) sudah disertakan di folder `vendor/`.

**Di GitHub Pages** (agar bisa dibuka lewat link):
1. Push repo ini ke GitHub.
2. Buka **Settings → Pages**, pilih *Deploy from a branch*, branch `main`, folder `/ (root)`, lalu **Save**.
3. Setelah sekitar satu menit, dashboard tersedia di `https://<username>.github.io/<nama-repo>/`.

> ⚠️ Repo ini berisi data kontrak dan pemakaian di folder `data/`. Jadikan repo **Private** bila data tersebut tidak boleh dilihat publik. Pada GitHub Free, GitHub Pages hanya tersedia untuk repo publik; untuk repo privat diperlukan GitHub Pro/Team/Enterprise, atau jalankan saja dari komputer sendiri.

## Penyimpanan data: penting untuk dipahami

- Data bawaan diambil dari `data/master-default.js` (kontrak & tarif) dan `data/pemakaian-awal.js` (pemakaian).
- Perubahan dari menu Upload dan Master disimpan di **browser masing-masing pengguna** (localStorage). Orang lain tidak otomatis melihatnya.
- Agar perubahan berlaku untuk semua orang:
  1. Di menu Upload, klik **Unduh pemakaian-awal.js**; di menu Master, klik **Unduh master-default.js**.
  2. Ganti file dengan nama yang sama di folder `data/` repo, lalu commit & push.
  3. Pengguna yang pernah menyimpan perubahan di browsernya klik **Kembali ke data bawaan** / **Kembali ke master bawaan** agar memakai data terbaru dari repo.

## Struktur folder

```
├── index.html              Halaman dashboard (3 menu)
├── assets/style.css        Tampilan (mendukung mode gelap & layar HP)
├── js/
│   ├── hitung.js           Logika perhitungan (dipakai browser & tes)
│   ├── xlsx-reader.js      Pembaca file .xlsx tanpa library tambahan
│   └── app.js              Tampilan, grafik, upload, master data
├── data/
│   ├── master-default.js   Kontrak & tarif bawaan
│   └── pemakaian-awal.js   Data pemakaian bawaan (Agustus 2024 – Oktober 2026)
├── vendor/d3.min.js        Library grafik d3 v7 (lisensi ISC, lihat vendor/LICENSE-d3.txt)
└── tests/                  Tes otomatis (Node.js)
```

## Pengujian

Membutuhkan [Node.js](https://nodejs.org) versi 18 atau lebih baru.

```bash
npm test                                   # cek perhitungan vs angka Excel
XLSX=path/ke/Rekap.xlsx npm test           # sekaligus cek pembaca Excel dengan file asli
```

Tes memastikan, antara lain, total tagihan s/d Oktober 2026 = Rp 10.582.300.000, realisasi 147% dari ideal, proyeksi Rp 21.398.792.500, serta pembagian pemakaian yang benar saat ganti kontrak.

## Kebutuhan browser

Chrome/Edge 80+, Firefox 113+, atau Safari 16.4+. Pembaca Excel memakai `DecompressionStream` bawaan browser.
