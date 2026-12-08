# SOP Operasional Harian — Staf Gudang (`WAREHOUSE_STAFF`)
**Susu Laris Karawang (`SusuLarisWMS`)**

---

## 1. Login & Pantauan Prioritas Harian
1. Buka **`SusuLarisWMS.exe`**, masukkan **Username** (contoh: `gudang_budi`) dan **Password**, lalu klik **Sign In**.
2. Pada **Dashboard Gudang**:
   - **Antrean Isi Ulang Rak (Kiri):** Menampilkan daftar SKU yang stok rak tokonya sudah di bawah batas minimum.
   - **Barang Mendekati Kedaluwarsa (Kanan):** Menampilkan batch di gudang maupun rak yang akan kedaluwarsa dalam <= 14 hari atau sudah lewat batas.

---

## 2. Menerima Barang Masuk dari Supplier (`Inbound Barang`)
Gunakan menu **`Inbound Barang`** setiap kali truk distributor datang membawa Surat Jalan:
1. **Isi Card `1. Data Surat Jalan` (Wajib Lengkap Sebelum Scan):**
   - Pilih **`Pemasok *`** (bisa diketik untuk cari cepat di dropdown).
   - Pastikan **`No. Batch *`** terisi (klik **`Auto-Generate`** bila ingin dibuatkan otomatis, atau samakan dengan nomor batch/lot faktur).
   - Isi **`No. Surat Jalan *`** dan **`No. Polisi Truk *`** (contoh: `B 9412 KRT`). Isi **`Catatan`** bila ada kondisi khusus (misal kondisi segel/dus).
   - Setelah 4 kolom wajib terisi, bagian **`2. Daftar Barang Masuk`** otomatis aktif.
2. **Scan / Input Daftar Barang Masuk:**
   - Pilih mode satuan default: **`MODE: DUS`** (untuk penerimaan karton/dus) atau **`MODE: PCS`** (untuk satuan eceran).
   - Scan barcode karton/satuan pada kolom scan (tekan Enter), atau pilih produk lewat dropdown lalu klik **`+ Tambah`**.
   - Sesuaikan kolom **`QTY`** langsung di tabel jika jumlah dus/pcs lebih dari 1.
   - Periksa kolom **`HARGA BELI`** (sudah terisi otomatis dari harga modal terakhir): ubah di tabel atau lewat panel bulk bila ada penyesuaian harga faktur supplier.
3. **Isi Tanggal Produksi, Tanggal Kedaluwarsa & Lokasi Gudang:**
   - Centang baris barang (atau klik **`Pilih Semua`**).
   - Pada bar pengisian cepat: atur **`Tgl Prod`**, **`Tgl Exp`** (atau ketik 6 digit **`DDMMYY`**, contoh `150827` untuk 15 Agu 2027), dan pilih **`Gudang`** tujuan.
   - Klik **`Terapkan ke Item Terpilih`**.
   - Periksa kolom **`STATUS`**:
     - Hijau **`LAYAK (Sisa ... hr)`**: Memenuhi standar umur simpan toko.
     - Merah **`DITOLAK (< Min ... hr)`**: Sisa umur simpan terlalu pendek dan tidak boleh masuk stok aktif.
4. **Simpan & Cetak Label Batch:**
   - Klik **`Simpan & Cetak Label`** di kanan bawah.
   - Jika ada item berstatus **`DITOLAK`**, sistem meminta konfirmasi untuk mencatat penolakan ke Log Aktivitas dan mengeluarkannya dari daftar masuk.
   - Setelah sukses, jendela **Cetak Barcode Batch** terbuka — tempelkan label batch pada tumpukan dus di gudang agar pemantauan kedaluwarsa akurat.

---

## 3. Mengisi Ulang Rak Toko (`Isi Ulang Rak`)
Lakukan setiap pagi sebelum toko buka dan setiap kali ada rak yang mulai menipis:
1. Klik menu **`Isi Ulang Rak`** (atau klik baris di Dashboard lalu tombol **`Isi Rak →`**).
2. Pada tabel atas **`Daftar Perlu Isi Ulang`**, klik produk yang kolom **`KEKURANGAN`**-nya paling besar.
3. Pada panel **`Pindah Stok Gudang → Rak Toko`**:
   - Periksa **`Tujuan Rak Toko`** (otomatis memilih rak sesuai kategori produk).
   - Masukkan **`Qty Pindah`** (bawaan terisi sejumlah kekurangan rak).
   - Biarkan pilihan **`Otomatis Kedaluwarsa Terdekat (Disarankan)`** agar sistem otomatis mengambil stok gudang yang tanggal kedaluwarsanya paling dekat (**FEFO**).
   - Periksa tabel preview di kanan (**`Rencana Ambil Barang`**) untuk melihat rak gudang mana dan batch mana yang harus diambil fisik.
4. Klik **`Konfirmasi Pindah ke Rak`**, lalu pindahkan barang fisik dari gudang ke rak pajang sesuai batch yang tertera.

---

## 4. Cek Stok Batch & Barang Kedaluwarsa (`Stok & Audit`)
1. Buka menu **`Stok & Audit`** di sidebar kiri:
   - Tab **`Stok per Batch & Lokasi`**: Gunakan tombol filter **`Semua Area`**, **`Gudang`**, **`Rak Toko`**, atau **`Expired Only`** untuk mengecek posisi stok tiap batch.
   - Tab **`Mutasi Stok`**: Melacak riwayat barang masuk, pindah rak, terjual, hingga penyesuaian.
2. Jika ditemukan barang fisik di rak/gudang yang sudah melewati tanggal kedaluwarsa (`EXPIRED`), segera pisahkan barang dari rak pajang agar tidak terbeli pelanggan, lalu laporkan ke **Owner / Admin** untuk proses pemusnahan (`Write-Off Expired`).

