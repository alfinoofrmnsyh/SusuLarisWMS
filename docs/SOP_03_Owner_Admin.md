# SOP Pengawasan & Keuangan — Owner / Admin (`ADMIN`)
**Susu Laris Karawang (`SusuLarisWMS`)**

---

## 1. Login & Ringkasan Eksekutif Harian (`Dashboard`)
1. Buka **`SusuLarisWMS.exe`**, masukkan **Username** (`admin`) dan **Password**, lalu klik **Sign In**.
2. Pada **Dashboard Utama**:
   - **Banner & Highlight Card Kanan Atas:** Menampilkan **`Nilai Persediaan Aktif`**, total SKU/batch aktif, serta **`LABA KOTOR HARI INI`**.
   - **Kalender 7 Hari & Kartu Stok:** Klik pil **`SKU Defisit`** untuk langsung membuka halaman isi ulang rak, atau klik **`Lihat jadwal kedaluwarsa`** untuk menyaring batch **`H-7`**.
   - **4 Kartu KPI:** Memantau **`TOTAL STOK AKTIF`**, **`OMZET HARI INI`** (beserta transaksi & laba), **`KRITIS H-7 (PROMO 30%)`**, dan **`PERINGATAN H-14 (15%)`**.
   - **Pantauan Kedaluwarsa Batch & Grafik Kategori:** Klik **`Export Excel`** di kanan atas hero banner untuk mengunduh laporan stok & EWS dalam format `.xlsx`.

---

## 2. Analisa Laba Kotor & Laporan Keuangan (`Laporan Keuangan` / `FIN01`)
Menu khusus Owner untuk mengevaluasi kinerja finansial harian/bulanan:
1. Klik menu **`Laporan Keuangan`** di sidebar kiri (seksi **MASTER & KEUANGAN**).
2. Pilih rentang tanggal (**`Dari`** & **`Sampai`**) atau klik preset cepat (**`Hari Ini`**, **`7 Hari`**, **`Bulan Ini`**), lalu klik **`Tampilkan`**.
3. Pantau **4 KPI Keuangan**:
   - **`TOTAL OMZET`**: Total penjualan bersih pada periode terpilih.
   - **`TOTAL MODAL (HPP)`**: Total biaya pokok dari batch barang yang terjual.
   - **`LABA KOTOR BERSIH`**: Keuntungan kotor aktual beserta persentase **Margin (%)**.
   - **`TOTAL PIUTANG AKTIF`**: Total sisa tagihan **Tempo** warung yang belum terlunasi saat ini.
4. Evaluasi dua tabel analitik:
   - **Rincian Pendapatan & Metode Bayar + Rekap Harian:** Memantau kas masuk tunai, QRIS, Debit, DP Tempo, dan pelunasan piutang serta tren profit harian.
   - **Produk Paling Menguntungkan:** Mengurutkan SKU susu dari penyumbang laba kotor tertinggi.
5. Klik **`Export Excel (CSV)`** untuk menyimpan laporan ke format `.csv` atau `.xlsx`.

---

## 3. Pengawasan Piutang Warung & Penyesuaian Stok
- **Kontrol Piutang (`Riwayat & Retur` → Tab `Piutang Warung`):**
  - Nota Tempo yang melewati jatuh tempo otomatis disorot merah **`JATUH TEMPO`**.
  - Klik baris nota untuk melihat riwayat cicilan dan menerima pelunasan (`CASH` / `TRANSFER`).
- **Stok Opname & Write-Off Expired (`Stok & Audit`):**
  - Di tab **`Stok per Batch & Lokasi`**, Admin dapat melihat kolom **`HARGA MODAL`** dan **`MARGIN`**.
  - Gunakan **`Stock Adjustment`** jika hasil stok opname fisik berbeda dengan sistem (wajib mengisi alasan audit).
  - Gunakan **`Write-Off Expired`** untuk mengeluarkan batch kedaluwarsa dari stok aktif secara resmi dan tercatat di **`Log Aktivitas`**.

---

## 4. Pengelolaan Master Data & Akun Pengguna
1. **Master Data (`Master Data`):**
   - **Tab `Master Produk`:** Tambah/edit SKU baru, barcode pcs, barcode dus, **`Isi/Dus`**, **`Harga Jual Pcs`**, **`Harga Modal Pcs (HPP)`**, **`Harga Jual per Dus`**, batas minimal umur simpan terima barang (**`Min. Shelf-Life`**), serta batas minimum rak/gudang.
   - **Tab `Master Supplier` & `Lokasi & Rak`:** Kelola distributor susu dan kode rak toko/gudang.
2. **Manajemen User (`Manajemen User`):**
   - Tambah akun baru untuk kasir (`CASHIER`), gudang (`WAREHOUSE_STAFF`), atau admin (`ADMIN`), serta nonaktifkan akun pegawai yang sudah tidak bekerja.
3. **Tips Sebelum Go-Live / Serah Terima:**
   - Ganti password bawaan akun `admin`, `gudang_budi`, dan `kasir_siti` melalui menu **`Manajemen User`**.
   - Lakukan backup database `db_minimarket_fefo` secara berkala melalui SQL Server Management Studio (SSMS).

