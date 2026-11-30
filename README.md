# Aplikasi Otomatisasi Rekap POS ke Google Spreadsheet

Aplikasi web berbasis Python (Flask) untuk mengolah file export kasir POS secara otomatis ke format Master Google Spreadsheet lengkap dengan rumus formula (`SUM`, diskon, pajak, alokasi rekening).

## 🚀 Cara Menjalankan

Cukup **klik ganda (double click)** file:
`start_web.bat`

Atau melalui terminal/PowerShell:
```powershell
python app.py
```
Aplikasi web akan otomatis terbuka di browser pada alamat:
`http://127.0.0.1:5000`

---

## 📋 Fitur Utama
1. **Drag & Drop Upload:** Cukup seret file Excel mentah kasir (`Riwayat Transaksi-*.xlsx`).
2. **Pilihan Target Sheet:** Pilih bulan tujuan (`Nov`, `Des`, `Jan`, dst.).
3. **Kalkulasi Rumus Lengkap:**
   - Subtotal per struk (`=SUM(I...:I...)`)
   - Diskon NAV 20% (`=J...*20%`)
   - Pajak PB1 10% (`=J...*10%`) untuk Non-NAV
   - Penjualan Bersih (`=J...-K...+L...`)
   - Pemisahan Dana Tunai (O), Rek BCA (P), Rek PT (Q)
   - Baris Total Bulanan di Baris 5 (`=SUM(...)`)
4. **Download Excel:** Mengunduh file `.xlsx` siap pakai dengan seluruh formula aktif.
5. **Kirim Langsung ke Google Spreadsheet:** Sinkronisasi online via Google Apps Script Webhook.

---

## 🔗 Panduan Kirim Langsung ke Google Sheets (1 Menit Setup)
1. Buka Google Spreadsheet Anda.
2. Klik menu **Extensions** (Ekstensi) > **Apps Script**.
3. Hapus kode bawaan, lalu copy-paste seluruh isi file `google_apps_script.js`.
4. Klik **Deploy** (Terapkan) > **New deployment** (Penerapan baru).
5. Pilih type **Web app**:
   - *Execute as:* **Me**
   - *Who has access:* **Anyone**
6. Klik **Deploy**, beri izin Google jika diminta, lalu salin **Web App URL**-nya.
7. Tempelkan URL tersebut ke tombol *"Kirim Langsung ke Google Sheets"* di web aplikasi.
