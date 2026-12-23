# Harmoni Analitik Penjualan

Analitik penjualan Olsera + Rekomendasi Stok. Satu file `index.html` (compat SDK, Chart.js). `generate.py` tidak dipakai lagi — edit `index.html` langsung.
Firebase project `harmoni-indonesia` (auth Portal, akses `apps.harmoni_analitik`; role admin = Owner/Admin, selain itu operator).
Aturan kerja lintas app: lihat `harmoni-indonesia/CLAUDE.md`.

## Data
- `penjualan` (Owner/Admin, per bulan) → ringkasan `penjualan_operator` (dibaca operator & Stok Manager).
- Upload stok Olsera (Toko/Gudang) → `settings/stok_fisik` + ikut menulis Stok Manager (`sinkronKeStokManager`, project harmoni-stok; tandai `modal_baru_olsera` bila modal naik >10%).
- `settings/modal_produk` (dari Stok Manager): modal (`MODAL_SM`, dipakai lebih dulu di `skuInfo`), supplier utama (`SUP_SKU`), lama kirim (`SUP_INFO`), harga per supplier (`h`).
- `settings/final_order` — Final Order (cloud; localStorage hanya cadangan).

## Rekomendasi Stok
- `rek_qty` = rata-rata N bulan (3/6/12) × faktor tren / musiman. `targetStok(s)` = rek_qty + laku/hari × lama kirim supplier → dipakai Rek. Stok & Perlu Beli.
- Filter: perlu beli / cukup / kosong & laku / hampir habis & laku / kosong / toko kosong gudang ada; filter kategori, tren, supplier.
- Excel/CSV mengikuti kolom yang tampil (panel Kolom).

## Uji
Di sandbox CDN Chart.js tidak termuat → skrip berhenti di bagian grafik; uji fungsi dengan mengekstrak potongan kode (lihat riwayat sesi).

## Barang Custom (`js/custom.js`, tab 🧵 Owner/Admin)
- Upload laporan Olsera **Item Penjualan berdasarkan Tanggal** (Excel; PDF juga dibaca lewat pdf.js — posisi kolom tetap). Item custom = Unit kosong & Modal 0 (nama diketik kasir). Jenis = teks dalam kurung di akhir nama.
- Simpan `penjualan_custom/{YYYY-MM}` {rows:[{t,no,k,p,i,j,q,r}], semua:{omzet,baris}} (Owner/Admin) + `penjualan_custom_ringkas/{YYYY-MM}` {j:[{k,q}]} untuk Stok Manager (kebutuhan bahan custom di Daftar Belanja). Upload ulang bulan sama = ganti.
- Upload boleh ZIP (JSZip). Dokumen bulan juga menyimpan `kanal` {Toko|Shopee|Tokopedia|TikTok: {omzet,qty,struk}} & `topKanal` (200 barang teratas per marketplace) dari prefiks no. pesanan (SP… Shopee, INV… Tokopedia) → tab 🛍️ Toko vs Shopee. Baris "Custom" di Top Produk bisa diklik → tab 🧵 periode sama.
- Top Produk punya kolom Stok Toko/Gudang (jumlah SKU produk+varian dari `settings/stok_fisik`).

## Multi-outlet (`js/outlet.js`) — Tahap 1
- Jenis **mandiri** (id `mandiri-…`, mis. Harmonis Sentral = `mandiri-harmonis-sentral`): punya penjahit sendiri, tidak pesan ke HQ (bagian pesan disembunyikan, rules menolak `outlet_pesanan` outlet mandiri). Data `outlet_penjualan/custom/stok/ringkas` outlet mandiri hanya Owner + staf outlet itu (rules `outletMandiri`/`hqBolehOutlet`). Selain Owner: outlet mandiri disaring dari daftar, `outlet_ringkas` dibaca per dokumen (list query akan ditolak). Jenis mandiri ditentukan dari id → tidak bisa diubah setelah dibuat.
- Modal seragam outlet mandiri (`js/harga-penjahit.js`): `harga_penjahit/harmonis_sentral` (Sistem Penjahit) + pencocokan bersama `settings/cocok_penjahit` (sama dengan Stok Manager); hanya status `cocok` yang dipakai, tebakan = saran dengan tombol ✓ Benar. Membungkus `rebuildAllData`: baris cocok → hpp = qty × harga penjahit, profit = omzet − hpp (`_pj`). `window._rowsTerakhir` diisi `rebuildAllData` supaya bisa diolah ulang bila data termuat lebih dulu. Kartu 🧵 di Dashboard: ringkasan + pilih produk untuk seragam yang belum cocok (admin outlet / Owner).
- Tiap cabang/titik punya akun Olsera sendiri. `?outlet=ID` = mode outlet: upload "Penjualan berdasarkan SKU" disimpan `outlet_penjualan/{outlet}__{bulan}` {outlet, bulan, rows} (bukan `penjualan`), tanpa localStorage, tanpa ringkasan operator; stok HQ tidak dipakai; tab Inventori/Rekomendasi/Custom/Shopee disembunyikan.
- Staf outlet = Portal `apps.harmoni_analitik.outlet` (dipaksa ke `?outlet=` miliknya, jadi admin untuk outletnya). Owner/Admin HQ (tanpa outlet) bisa pilih lokasi di period bar + tab 🏬 Outlet (perbandingan & kelola `outlet/{id}` {nama, tipe cabang|titik, jenis keluarga|mitra, pemilik, aktif} — tulis Owner).
- Ringkasan `outlet_ringkas/{outlet|hq}` {b:{'Jun-26':{omzet,profit,qty,baris}}} ditulis saat upload/data cloud berubah → perbandingan antar outlet tanpa memuat data mentah (siap ribuan outlet).
- Rules: `adminHQ()` = adminAnalitik tanpa outlet (penjualan, penjualan_custom*, penjualan_operator write); `stafOutlet()` hanya dokumen outletnya.
- Tahap 2–3 (`js/outlet-stok.js`, tab 📦 Stok & Pesan ke HQ, mode outlet): upload export produk Olsera outlet → `outlet_stok/{outlet}` {stok, info, sendiri}; laku/bln = rata-rata 3 bulan `outlet_penjualan`; Keluarga boleh tandai "produksi sendiri" (tidak dipesan), Mitra semua dari HQ; barang custom dikecualikan. Usulan = laku × lama stok − stok − sedang dipesan → `outlet_pesanan` {outlet, outletNama, jenis, status diajukan|dikirim|ditolak|diterima|batal, items[{sku,nama,qty,kirim,terima}]}. HQ memproses di Stok Manager → Belanja (📥); outlet konfirmasi diterima → stok outlet + qty terima.
- "Stok sendiri" outlet Keluarga ditetapkan Owner: `outlet.stokSendiri` (kata kunci nama/kategori) di form Outlet — barang cocok tidak diusulkan/dipesan ke HQ. Mitra = semua dari HQ.
- Custom yang distok: `settings/custom_stok` {kata:['TOPI','DASI',…]} (Owner, kartu 🧢 di tab 🧵) → usulan siapkan per jenis (rata-rata 3 bln). Outlet upload Item Penjualan akunnya sendiri → `outlet_custom/{outlet}__{YYYY-MM}`; di tab 📦 bagian 🧢 pesan custom ke HQ (item sku `CUSTOM:<jenis>`, `custom:true`, HQ menyiapkan/produksi).
- Tahap 4 (belum): tarik otomatis via API Olsera ke koleksi yang sama (`outlet_penjualan`, `outlet_stok`, `penjualan_custom`) — tunggu dokumentasi API Olsera.

## 📋 Ringkasan Pesanan (Des 2026)
- Tombol di toolbar Semua Produk (HQ, admin/operator): daftar SKU yang diisi di kolom 🛒 Pesan (`settings/final_order`), dipilah per supplier (`SUP_SKU`/`SUP_INFO` dari `modal_produk`) atau kategori; filter supplier/kategori/cari; ubah qty langsung; Excel; 💬 kirim ke supplier = link manual `api.whatsapp.com/send` (nomor `SUP_INFO[nama].wa`); 🗑️ kosongkan yang tampil; link "Buat PO" → Stok Manager `#belanja&kat=…&final=1`. Est. modal hanya admin.

## Tampilan & uji UI
- Angka/uang di tabel tidak boleh terpecah baris (`td.tr, td.num, td.tc, th` nowrap); kolom Produk tabel Top/Semua Produk min 210px; KPI Dashboard 2 kolom di HP (≤600px). Tabel dengan kolom sticky (`#tbInv`, `#tbStok`) jangan diubah lebar kolomnya tanpa menyesuaikan `left:`.
- Uji Playwright: muat lewat origin palsu `http://an.test/`, data penjualan contoh di `localStorage.olsera_rawrows` (format baris Olsera: bulan `Jan-26`/`Agt-26`, divisi, kategori, produk, varian, sku, qty, omzet, hpp, profit), stub compat Firebase (users/{uid} role owner) + stub Chart/XLSX. Sapu 11 tab: kontras < 3 & elemen melebihi lebar layar (390/1280 px).
