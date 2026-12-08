# SOP Operasional Harian — Kasir (`CASHIER`)
**Susu Laris Karawang (`SusuLarisWMS`)**

---

## 1. Login & Persiapan Awal Shift
1. Buka aplikasi **`SusuLarisWMS.exe`**.
2. Masukkan **Username** (contoh: `kasir_siti`) dan **Password**, lalu klik **Sign In**.
3. Setelah masuk, perhatikan **Dashboard Kasir**:
   - Lihat panel **Barang Promo Mendekati Kedaluwarsa** di bagian kiri bawah: produk berlabel **`H-7 (-30%)`** dan **`H-14 (-15%)`** adalah prioritas untuk ditawarkan terlebih dahulu kepada pelanggan/pemilik warung.
   - Pastikan status di kanan atas bertuliskan **`● Online`**.

---

## 2. Melayani Transaksi Penjualan (`Kasir (POS)` / `F2` & `F12`)
1. Klik menu **`Kasir (POS)`** di sidebar kiri (atau tombol **`Buka Kasir`** di Dashboard).
2. **Input Barang:**
   - **Scan Barcode** produk (eceran/pcs atau barcode dus) di kolom **`Input Barang`** (tekan `F2` kapan saja untuk langsung memfokuskan kursor ke scan).
   - Atau pilih produk manual lewat dropdown **`Pilih Produk`** lalu klik **`+ Tambah`**.
   - Jika produk hanya tersisa stok kedaluwarsa di rak, sistem akan memblokir penjualan otomatis demi keamanan pelanggan.
   - Jika pembeli mengambil partai dus dan stok rak toko tidak cukup, sistem otomatis mengambil dari gudang (ditandai `Gudang (Ambil Dus)` di kolom **SUMBER STOK**).
3. **Atur Jumlah & Satuan:**
   - Gunakan tombol **`+1 Qty`**, **`-1 Qty`**, atau **`Hapus Item`** di atas daftar belanja.
   - Untuk mengubah transaksi satuan pcs menjadi grosir dus (atau sebaliknya), pilih baris barang lalu klik **`Ubah Dus / Pcs`**.
   - Jika barang mendekati kedaluwarsa, diskon promo **-15% / -30%** akan terhitung otomatis pada **Diskon Promo**.
4. **Pilih Metode Pembayaran:**
   - **CASH (Tunai):** Masukkan nominal di **`Uang Diterima (Rp)`** atau tekan tombol cepat (**`Uang Pas`**, **`20.000`**, **`50.000`**, **`100.000`**). Pastikan nominal cukup, lalu periksa **Kembalian**.
   - **QRIS / DEBIT:** Pilih pill **`QRIS`** atau **`DEBIT`**, pastikan pelanggan sudah berhasil melakukan pembayaran di EDC/QRIS toko.
   - **TEMPO (Piutang Warung Langganan):**
     1. Pilih pill **`TEMPO`**.
     2. Isi **`Nama Pelanggan / Warung *`** (wajib), **`No. HP / WA`** (opsional), dan pilih tanggal **`Jatuh Tempo *`** (bawaan otomatis +14 hari).
     3. Isi **`DP / Bayar Awal (Rp)`** (biarkan `0` jika belum ada DP). Sistem langsung menghitung **`Sisa Piutang`**.
5. **Selesaikan Transaksi:**
   - Klik **`Bayar & Cetak Struk (F12)`** (atau tekan tombol `F12`).
   - Pada jendela struk, klik **`Print Struk`** untuk mencetak ke printer thermal 80mm atau **`Simpan PNG`**, lalu klik **`Selesai`**.

---

## 3. Riwayat Transaksi, Pelunasan Piutang & Retur (`Riwayat & Retur`)
Buka menu **`Riwayat & Retur`** di sidebar kiri:
- **Tab `Riwayat Transaksi`:**
  - Filter berdasarkan rentang tanggal atau cari nomor invoice/nama pelanggan, lalu klik baris transaksi untuk melihat detail item atau klik **`Cetak Ulang Struk`**.
- **Tab `Piutang Warung`:**
  - Menampilkan daftar nota Tempo yang belum lunas (nota lewat jatuh tempo ditandai merah **`JATUH TEMPO`**).
  - Untuk menerima cicilan/pelunasan:
    1. Klik baris nota piutang di kiri.
    2. Di panel **`Terima Pembayaran`**, masukkan **`Nominal Bayar (Rp)`** (atau klik **`Bayar Lunas`** untuk sisa penuh).
    3. Pilih metode (**`CASH`** atau **`TRANSFER`**), isi catatan bila perlu, lalu klik **`Simpan Pelunasan`**.
- **Tab `Retur Pelanggan`:**
  - Cari nomor invoice (atau klik **`Proses Retur Invoice Ini ->`** dari Riwayat), pilih item & batch yang diretur, isi jumlah retur dan alasan, lalu klik **`Proses Retur`**.
  - Sistem otomatis mengembalikan barang layak jual ke rak, atau mencatat pemusnahan jika barang sudah kedaluwarsa.

---

## 4. Tutup Shift Kasir (`Tutup Shift`)
Dilakukan setiap akhir shift sebelum pulang / pergantian kasir:
1. Buka menu **`Tutup Shift`**.
2. Periksa ringkasan sistem: jumlah transaksi, omzet, net tunai, non-tunai (QRIS/Debit), dan total retur.
3. Hitung uang tunai fisik di laci kasir.
4. Masukkan **Modal Awal Laci (Rp)** dan **Uang Fisik Terhitung (Rp)**, lalu isi catatan bila ada selisih.
5. Klik tombol **`Tutup Shift & Simpan`**, lalu klik **`Sign Out`** di pojok kiri bawah sidebar.

