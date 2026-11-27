# Catat Duit

Aplikasi PWA catatan pengeluaran harian pribadi yang langsung terhubung ke Google Sheets, dirancang dengan alur **2 Fase**:

1. **Fase 1 (Bulan Pertama — Zero-Friction Capture):**
   Cukup catat **Nominal + Catatan + Metode bayar** (`QRIS`, `Cash`, `Transfer`, `E-Wallet`) dalam satu layar cepat tanpa perlu memilih kategori. Kolom `Kategori` di Google Sheets dibiarkan kosong.
2. **Fase 2 (Setelah Bulan Pertama — Kategorisasi, Budgeting & Evaluasi):**
   Setelah data 1 bulan terkumpul, salin data lewat tombol **Salin Data untuk Evaluasi** di tab Analisis untuk menyusun kategori sesuai kebiasaan belanja nyata, mengatur batas budget bulanan, mengaktifkan auto-kategorisasi via kata kunci, serta menyimpan catatan evaluasi bulanan di sheet `Evaluasi`.

## Struktur Google Sheets
Otomatis dibuat oleh `setup()` di `apps-script/Code.js`:
- `Transaksi`: `ID | Tanggal | Waktu | Jenis | Nominal | Catatan | Metode | Kategori | Sumber Kategori | Dibuat | Dihapus`
- `Budget`: `Kategori | Batas Bulanan | Kata Kunci | Aktif | Diubah`
- `Evaluasi`: `Bulan | Total Keluar | Total Masuk | Catatan Evaluasi | Diubah`

## Deployment
- **Frontend (GitHub Pages):** `https://mzidanal22.github.io/catat-duit/`
- **Backend (Apps Script):** berada di folder `apps-script/`, deploy dengan `clasp push --force` dan `clasp deploy`.
