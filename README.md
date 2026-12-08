# SusuLarisWMS — Sistem Manajemen Gudang (FEFO) & Kasir POS Terpadu

**SusuLarisWMS** (*Susu Laris Karawang Warehouse Management & POS System*) adalah aplikasi desktop berbasis **.NET 10 Windows Forms (VB.NET)** dan **Microsoft SQL Server** yang dirancang untuk mengelola operasional distribusi grosir dan ritel produk susu serta kebutuhan minimarket dengan kepatuhan ketat terhadap prinsip **FEFO (*First-Expired, First-Out*)**.

Sistem ini menyatukan pencatatan penerimaan barang dari pemasok (*inbound*), manajemen *batch* & tanggal kedaluwarsa otomatis, isi ulang rak toko (*replenishment*), terminal kasir (*Point of Sale*) multi-satuan (`DUS` / `PCS`), manajemen piutang warung (*Tempo*), hingga laporan laba kotor (*HPP & Margin*) dalam satu antarmuka desktop modern bergaya **Soft Sage & Fresh Lime Bento UI**.

---

## Fitur Utama

- **Strict FEFO Engine & Promo Kedaluwarsa Otomatis**
  - Validasi umur simpan minimum (*Minimum Shelf-Life*) saat penerimaan barang dari truk pemasok.
  - Alokasi stok otomatis berdasarkan tanggal kedaluwarsa terdekat (*earliest-expiry first*) saat *replenishment* rak maupun *checkout* kasir.
  - **Early Warning System (EWS)** bertingkat: `PANTAUAN H-30`, `PROMO H-14 (-15%)`, `PROMO H-7 (-30%)`, serta pemblokiran otomatis penjualan untuk *batch* berstatus `EXPIRED`.
- **Terminal Kasir POS Terpadu (`POS01`–`POS04`)**
  - Dukungan *barcode scanner* (`F2`) untuk satuan eceran (`PCS`) maupun grosir (`DUS`), dengan konversi unit otomatis dan fallback pengambilan stok gudang.
  - Metode pembayaran fleksibel: **Tunai (`CASH`)**, **QRIS**, **Debit**, dan **Tempo (Piutang Warung)** lengkap dengan pencatatan DP, jatuh tempo, serta pelunasan cicilan.
  - Cetak struk termal 80mm / ekspor PNG, penanganan retur pelanggan berbasis pemeriksaan FEFO, dan rekonsiliasi tutup shift kasir.
- **Pelacakan Batch, Audit Trail & Barcode Label**
  - Pembuatan dan pencetakan label barcode **Code-128** per *batch* menggunakan **ZXing.Net**.
  - Kartu mutasi stok (*Stock Movement Ledger*), *Stock Adjustment* (opname), *Write-Off Expired*, serta *Immutable Audit Trail*.
- **Analitik Keuangan & Laporan Laba Kotor (`FIN01`)**
  - Perhitungan omzet bersih, total modal (*HPP per batch*), laba kotor, persentase margin, rekap metode pembayaran, peringkat produk paling menguntungkan, dan ekspor laporan ke **Excel (`.xlsx`)** menggunakan **ClosedXML**.
- **Navigasi T-Code ala Enterprise & RBAC**
  - *Quick-jump* berbasis T-Code (`Ctrl+T`) seperti `WMS01`–`WMS05`, `POS01`–`POS04`, `RPT01`–`RPT03`, `MST01`–`MST03`, `FIN01`, dan `SYS01` dengan kontrol akses berbasis peran (**`ADMIN`**, **`WAREHOUSE_STAFF`**, **`CASHIER`**).

---

## Arsitektur & Teknologi

| Komponen | Spesifikasi |
| :--- | :--- |
| **Platform & Runtime** | .NET 10 (`net10.0-windows`), Windows Forms (VB.NET, `Option Strict On`, `Option Explicit On`) |
| **Database** | Microsoft SQL Server (`db_minimarket_fefo`) via `Microsoft.Data.SqlClient` |
| **Desain UI/UX** | Custom **Soft Sage & Fresh Lime Bento UI** (`#F2F8EA` Canvas, `#E3F0D4` Surface, `#D1E4BC` Border, `#214A11` Forest Primary, `#A1E35B`/`#BCEE7E` Hero Gradient) |
| **Ekspor & Barcode** | `ClosedXML` (`0.105.1`) untuk ekspor `.xlsx`, `ZXing.Net` (`0.16.11`) untuk label barcode Code-128 |
| **Arsitektur Kode** | Layered Architecture (`Config`, `Models`, `DataAccess`, `Services`, `UI`, `Forms`, `Views`) |

### Struktur Direktori

```text
SusuLarisWMS/
├── SusuLarisWMS.slnx                  # Solution file (.NET 10)
├── Portfolio_SusuLarisWMS.pptx        # Dek presentasi portofolio sistem
├── docs/
│   ├── screenshots/                   # Tangkapan layar aplikasi untuk dokumentasi
│   ├── SOP_01_Kasir.md                # SOP operasional kasir (CASHIER)
│   ├── SOP_02_Staf_Gudang.md          # SOP staf gudang & FEFO (WAREHOUSE_STAFF)
│   └── SOP_03_Owner_Admin.md          # SOP owner, keuangan & audit (ADMIN)
└── SusuLarisWMS/
    ├── SusuLarisWMS.vbproj            # Konfigurasi proyek VB.NET WinForms
    ├── Program.vb                     # Entry point aplikasi & siklus sesi login
    ├── appsettings.json               # Template konfigurasi koneksi SQL Server
    ├── Assets/                        # Logo & ikon aplikasi
    ├── Config/                        # AppSession, DatabaseConfig, TCodeRouter
    ├── DataAccess/                    # SqlHelper & Repository SQL Server
    ├── Database/                      # Skema awal SQL & skrip migrasi (v2–v6)
    ├── Forms/                         # FrmLogin, FrmMain, dan modal dialog
    ├── Models/                        # Entitas domain & DTO laporan
    ├── Services/                      # FefoEngineService, PosService, ExportService, dll.
    ├── UI/                            # BentoTheme & komponen kontrol kustom BentoControls
    └── Views/                         # UserControl per modul (Dashboard, POS, Inbound, Audit, dll.)
```

---

## Galeri Antarmuka (UI/UX Showcase)

| Modul & T-Code | Pratinjau Antarmuka | Ringkasan Fungsional |
| :--- | :---: | :--- |
| **Autentikasi & Login** | ![Login SusuLarisWMS](docs/screenshots/login.png) | Halaman masuk berbasis peran (*Role-Based Access Control*) untuk `ADMIN`, `WAREHOUSE_STAFF`, dan `CASHIER` dengan identitas visual *Soft Sage Bento UI*. |
| **Dashboard EWS (`WMS01`)** | ![Dashboard EWS](docs/screenshots/dashboard.png) | Ringkasan KPI stok aktif, omzet & laba kotor harian, kalender EWS 7 hari, pemantauan batch kritis `H-7`/`H-14`, serta ekspor Excel langsung. |
| **Kasir Minimarket POS (`POS01`)** | ![Terminal Kasir POS](docs/screenshots/kasir-pos.png) | Terminal kasir cepat dengan scan barcode `F2`, dukungan satuan `PCS`/`DUS`, diskon promo otomatis FEFO, serta pembayaran Tunai, QRIS, Debit, dan Tempo. |
| **Inbound Barang (`WMS02`)** | ![Inbound Barang](docs/screenshots/inbound-barang.png) | Penerimaan truk & Surat Jalan dengan validasi sisa umur simpan otomatis (`LAYAK` vs `DITOLAK`), input cepat `DDMMYY`, dan cetak label batch Code-128. |
| **Stok & Audit (`RPT01`–`RPT03`)** | ![Stok dan Audit](docs/screenshots/stok-audit.png) | Pemantauan stok per batch & lokasi (*Gudang* vs *Rak Toko*), kartu mutasi stok, *Stock Adjustment*, *Write-Off Expired*, serta jejak audit (*Audit Trail*). |
| **Laporan Keuangan (`FIN01`)** | ![Laporan Keuangan](docs/screenshots/lap-keuangan.png) | Analisa total omzet, total modal (*HPP*), laba kotor bersih, piutang Tempo aktif, rekap harian per metode bayar, dan daftar SKU paling menguntungkan. |

---

## Dokumentasi Tambahan & Materi Presentasi

- **Dek Presentasi Portofolio:** [Portfolio_SusuLarisWMS.pptx](./Portfolio_SusuLarisWMS.pptx) — Ringkasan studi kasus, alur bisnis FEFO, dan nilai tambah sistem.
- **Panduan Operasional Standar (SOP):**
  - [SOP Kasir (`CASHIER`)](docs/SOP_01_Kasir.md)
  - [SOP Staf Gudang (`WAREHOUSE_STAFF`)](docs/SOP_02_Staf_Gudang.md)
  - [SOP Owner & Admin (`ADMIN`)](docs/SOP_03_Owner_Admin.md)

---

## Menjalankan Proyek Secara Lokal (Evaluasi Teknis)

1. **Prasyarat:**
   - Windows 10/11 dengan **.NET 10 SDK** (`net10.0-windows`).
   - **Microsoft SQL Server** (LocalDB / Express / Developer).
2. **Inisialisasi Database:**
   - Jalankan skrip pada `SusuLarisWMS/Database/` secara berurutan di SQL Server Management Studio (SSMS) dimulai dari `init_db_minimarket_fefo.sql` beserta skrip migrasi terkait untuk membentuk database `db_minimarket_fefo`.
3. **Konfigurasi Koneksi:**
   - Sesuaikan `SusuLarisWMS/appsettings.json` atau atur environment variable `SUSULARISWMS_CONNECTION_STRING` untuk koneksi lokal Anda (file override lokal seperti `appsettings.Local.json` telah diabaikan oleh `.gitignore`).
4. **Build & Run:**
   ```powershell
   dotnet build SusuLarisWMS.slnx
   dotnet run --project SusuLarisWMS/SusuLarisWMS.vbproj
   ```

---

## Hak Cipta & Ketentuan Evaluasi (License)

**Copyright (c) 2026 Alfino Firmansyah. All Rights Reserved.**

Repository ini dipublikasikan secara terbatas **hanya untuk keperluan evaluasi teknis dan peninjauan portofolio rekrutmen**. Dilarang keras menyalin, memodifikasi, mendistribusikan ulang, atau menggunakan kode sumber maupun aset di dalamnya untuk keperluan komersial atau produksi tanpa izin tertulis dari pemegang hak cipta.

Lihat ketentuan lengkap pada berkas [LICENSE](./LICENSE).
